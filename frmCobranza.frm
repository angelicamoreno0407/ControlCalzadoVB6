VERSION 5.00
Object = "{F856EC8B-F03C-4515-BDC6-64CBD617566A}#8.0#0"; "fpSPR80.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmCobranza 
   BackColor       =   &H00BF6624&
   Caption         =   "Movimientos de cobranza"
   ClientHeight    =   9360
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   14655
   LinkTopic       =   "Form1"
   ScaleHeight     =   9360
   ScaleWidth      =   14655
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton btnAjustar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Ajustar monto a lo abonado"
      Height          =   465
      Left            =   6000
      Style           =   1  'Graphical
      TabIndex        =   34
      Top             =   3375
      Width           =   1290
   End
   Begin VB.TextBox txtFolioSdoAFavor 
      Alignment       =   2  'Center
      Height          =   315
      Left            =   1950
      TabIndex        =   32
      Top             =   3375
      Visible         =   0   'False
      Width           =   1185
   End
   Begin VB.TextBox txtReferencia 
      BeginProperty DataFormat 
         Type            =   1
         Format          =   "#,##0.00"
         HaveTrueFalseNull=   0
         FirstDayOfWeek  =   0
         FirstWeekOfYear =   0
         LCID            =   2058
         SubFormatType   =   1
      EndProperty
      Height          =   315
      Left            =   1350
      TabIndex        =   30
      Top             =   2925
      Width           =   6060
   End
   Begin FPSpreadADO.fpSpread sprAFavor 
      Height          =   2865
      Left            =   7875
      TabIndex        =   13
      Top             =   750
      Width           =   6315
      _Version        =   524288
      _ExtentX        =   11139
      _ExtentY        =   5054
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
      SpreadDesigner  =   "frmCobranza.frx":0000
   End
   Begin VB.TextBox txtObservaciones 
      Height          =   315
      Left            =   1650
      TabIndex        =   4
      Top             =   2550
      Width           =   5760
   End
   Begin VB.TextBox txtMonto 
      Alignment       =   2  'Center
      BeginProperty DataFormat 
         Type            =   1
         Format          =   "#,##0.00"
         HaveTrueFalseNull=   0
         FirstDayOfWeek  =   0
         FirstWeekOfYear =   0
         LCID            =   2058
         SubFormatType   =   1
      EndProperty
      Height          =   315
      Left            =   855
      TabIndex        =   3
      Top             =   2175
      Width           =   1935
   End
   Begin VB.TextBox txtConcepto 
      Alignment       =   2  'Center
      Height          =   315
      Left            =   1125
      TabIndex        =   2
      Top             =   1800
      Width           =   735
   End
   Begin FPSpreadADO.fpSpread sprCargos 
      Height          =   4665
      Left            =   225
      TabIndex        =   20
      Top             =   4125
      Width           =   13965
      _Version        =   524288
      _ExtentX        =   24633
      _ExtentY        =   8229
      _StockProps     =   64
      EditModeReplace =   -1  'True
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      MaxCols         =   8
      MaxRows         =   1
      SpreadDesigner  =   "frmCobranza.frx":0520
   End
   Begin VB.ComboBox cboMonedas 
      Height          =   315
      Left            =   5685
      TabIndex        =   11
      Top             =   225
      Width           =   1875
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00BF6624&
      Height          =   645
      Left            =   3375
      TabIndex        =   18
      Top             =   0
      Width           =   1305
      Begin VB.OptionButton optA 
         BackColor       =   &H00BF6624&
         Caption         =   "A"
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   720
         TabIndex        =   10
         Top             =   255
         Width           =   495
      End
      Begin VB.OptionButton optB 
         BackColor       =   &H00BF6624&
         Caption         =   "B"
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   180
         TabIndex        =   9
         Top             =   255
         Value           =   -1  'True
         Width           =   495
      End
   End
   Begin VB.CommandButton btnGuardar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Guardar"
      CausesValidation=   0   'False
      Height          =   750
      Left            =   750
      Picture         =   "frmCobranza.frx":0B9E
      Style           =   1  'Graphical
      TabIndex        =   6
      Top             =   0
      Width           =   800
   End
   Begin VB.CommandButton btnImprimir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Imprimir"
      CausesValidation=   0   'False
      Height          =   750
      Left            =   1540
      MaskColor       =   &H8000000D&
      Picture         =   "frmCobranza.frx":1189
      Style           =   1  'Graphical
      TabIndex        =   7
      ToolTipText     =   "Imprimir"
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnNuevo 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Nuevo"
      Height          =   750
      Left            =   0
      Picture         =   "frmCobranza.frx":1A53
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnSalir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Salir"
      CausesValidation=   0   'False
      Height          =   750
      Left            =   2300
      Picture         =   "frmCobranza.frx":231D
      Style           =   1  'Graphical
      TabIndex        =   8
      Top             =   0
      Width           =   735
   End
   Begin VB.TextBox txtCliente 
      Alignment       =   2  'Center
      Height          =   315
      Left            =   930
      TabIndex        =   0
      Top             =   975
      Width           =   960
   End
   Begin VB.TextBox txtRazonSocial 
      Alignment       =   2  'Center
      Height          =   315
      Left            =   1455
      TabIndex        =   1
      Top             =   1365
      Width           =   1065
   End
   Begin MSComCtl2.DTPicker dtpFechaMov 
      Height          =   375
      Left            =   12375
      TabIndex        =   12
      Top             =   75
      Width           =   1650
      _ExtentX        =   2910
      _ExtentY        =   661
      _Version        =   393216
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Format          =   67502081
      CurrentDate     =   38759
   End
   Begin VB.Label Label8 
      BackStyle       =   0  'Transparent
      Caption         =   "Saldo Total:"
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
      Left            =   9675
      TabIndex        =   36
      Top             =   9000
      Width           =   1050
   End
   Begin VB.Label lblSaldo 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "0.00"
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
      Left            =   10725
      TabIndex        =   35
      Top             =   9000
      Width           =   1575
   End
   Begin VB.Label lblTipoSdoAFavor 
      BackStyle       =   0  'Transparent
      Caption         =   "Folio saldo a favor:"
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
      Left            =   225
      TabIndex        =   33
      Top             =   3405
      Visible         =   0   'False
      Width           =   1650
   End
   Begin VB.Label Label5 
      BackStyle       =   0  'Transparent
      Caption         =   "Referencia:"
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
      Left            =   225
      TabIndex        =   31
      Top             =   2985
      Width           =   1050
   End
   Begin VB.Label lblPorAbonar 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "0.00"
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
      Left            =   5475
      TabIndex        =   29
      Top             =   3855
      Width           =   1575
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "Por abonar:"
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
      Left            =   3975
      TabIndex        =   28
      Top             =   3855
      Width           =   1050
   End
   Begin VB.Label lblEtiqTotAbonado 
      BackStyle       =   0  'Transparent
      Caption         =   "Total abonado:"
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
      Left            =   225
      TabIndex        =   27
      Top             =   3885
      Visible         =   0   'False
      Width           =   1350
   End
   Begin VB.Label lblTotalAbonado 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "0.00"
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
      Left            =   1725
      TabIndex        =   26
      Top             =   3900
      Visible         =   0   'False
      Width           =   1575
   End
   Begin VB.Label Label6 
      BackStyle       =   0  'Transparent
      Caption         =   "Fecha abono:"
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
      Left            =   11100
      TabIndex        =   25
      Top             =   150
      Width           =   1245
   End
   Begin VB.Label Label4 
      BackStyle       =   0  'Transparent
      Caption         =   "Observaciones:"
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
      Left            =   225
      TabIndex        =   24
      Top             =   2610
      Width           =   1350
   End
   Begin VB.Label lblMonto 
      BackStyle       =   0  'Transparent
      Caption         =   "Monto:"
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
      Left            =   225
      TabIndex        =   23
      Top             =   2235
      Width           =   675
   End
   Begin VB.Label lblConcepto 
      BackStyle       =   0  'Transparent
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   1950
      TabIndex        =   22
      Top             =   1875
      Width           =   3555
   End
   Begin VB.Label Label1 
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
      ForeColor       =   &H00FFFFFF&
      Height          =   195
      Left            =   225
      TabIndex        =   21
      Top             =   1830
      Width           =   900
   End
   Begin VB.Label Label18 
      BackStyle       =   0  'Transparent
      Caption         =   "Moneda:"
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
      Left            =   4875
      TabIndex        =   19
      Top             =   255
      Width           =   750
   End
   Begin VB.Label Label2 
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
      Left            =   225
      TabIndex        =   17
      Top             =   1035
      Width           =   675
   End
   Begin VB.Label lblCliente 
      BackStyle       =   0  'Transparent
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   1950
      TabIndex        =   16
      Top             =   1050
      Width           =   5505
   End
   Begin VB.Label lblRazonSocial 
      BackStyle       =   0  'Transparent
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   2625
      TabIndex        =   15
      Top             =   1410
      Width           =   5010
   End
   Begin VB.Label Label58 
      BackStyle       =   0  'Transparent
      Caption         =   "Razón social:"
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
      Height          =   225
      Left            =   225
      TabIndex        =   14
      Top             =   1410
      Width           =   1215
   End
End
Attribute VB_Name = "frmCobranza"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim varAjustaMonto As Boolean

Private Sub LlenaReferencia()
    Dim varCadena As String
    Dim r As Integer
    txtReferencia = ""
    Dim varAbono As Double
    Dim varSaldo As Double
    
    With sprCargos
        If .MaxRows > 0 Then
            For r = 1 To .MaxRows
                .Row = r
                .Col = 7: varAbono = Val(Format(.Text, "#0.0000"))
                
                If varAbono > 0 Then
                    .Col = .MaxCols
                    .TypeButtonTextColor = vbRed
                    .TypeButtonText = "Cancelar"
                
                    .Col = 6: varSaldo = Val(Format(.Text, "#0.0000"))
                    .Col = 3
                    
                    If varSaldo > varAbono Then
                        If Trim(varCadena) = "" Then varCadena = Trim(.Text) Else varCadena = varCadena & ", " & Trim(.Text) & " a cta."
                    Else
                        If Trim(varCadena) = "" Then varCadena = Trim(.Text) Else varCadena = varCadena & ", " & Trim(.Text)
                    End If
                Else
                    .Col = .MaxCols
                    .TypeButtonTextColor = vbBlack
                    .TypeButtonText = "Pagar"
                End If
            Next
        End If
    End With
    
    txtReferencia = varCadena
End Sub

Private Sub VaciaCantidadesAbonadas()
    Dim r As Integer
    
    With sprCargos
        If .MaxRows > 0 Then
            For r = 1 To .MaxRows
                .Row = r
                .Col = .MaxCols: .TypeButtonText = "Pagar": .TypeButtonTextColor = vbBlack
                .Col = .MaxCols - 1: .Text = ""
            Next
        End If
    End With
    
    SumaAbonado
End Sub

Private Function ValidaAbonado() As Boolean
    SumaAbonado
    If Val(Format(lblTotalAbonado, "#0.00")) <> Val(Format(txtMonto, "#0.00")) Then
        ValidaAbonado = False
        Exit Function
    End If
    ValidaAbonado = True
End Function

Private Sub SumaAbonado()
    lblTotalAbonado = "0.00"
    lblPorAbonar = "0.00"
    
    With sprCargos
        If .MaxRows <= 0 Then Exit Sub
        
        Dim varAbonado As Double
        Dim abonospr
        Dim saldospr
        Dim r As Integer
        
        For r = 1 To .MaxRows
            .Col = .MaxCols - 1
            
            .Row = r
            varAbonado = varAbonado + Val(Format(.Text, "#0.00"))
            abonospr = Val(Format(.Text, "#0.00"))
            .Col = .MaxCols - 2
            saldospr = Val(Format(.Text, "#0.00"))
            If abonospr > saldospr Then
                MsgBox "Cuidado el abono " & abonospr & " es mayor que el saldo " & saldospr & ""
            End If
        Next
        
        lblTotalAbonado = Format(varAbonado, "#,##0.00")
        lblPorAbonar = Format(Val(Format(txtMonto, "#0.00")) - varAbonado, "#,##0.00")
        
        If varAbonado > 0 Then sprAFavor.Enabled = False Else sprAFavor.Enabled = True
    End With
    
    LlenaReferencia
    
End Sub

Private Sub LlenaSaldosAFavor()
    If Trim(txtCliente) = "" Then MsgBox "Indique el cliente", vbCritical, "Mensaje": Exit Sub
    
    Dim varTipoDoc As String
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    Dim r As Integer
    
    sprAFavor.MaxRows = 0
    
    If optA Then varTipoDoc = " and tipodoc = 'A' "
    If optB Then varTipoDoc = " and tipodoc = 'B' "
    
    rs.Open "select * from (" & _
        "select folionc as folio, 'NC' as Tipo, monto, saldo from encncctes where estatus='A' and cliente = " & Val(txtCliente) & " and moneda = " & cboMonedas.ItemData(cboMonedas.ListIndex) & " and saldo > 0 " & varTipoDoc & _
        " Union " & _
        "select folioanticipo as folio, 'Anticipo' as Tipo, monto, saldo from AnticiposCtes where cliente = " & Val(txtCliente) & " and moneda = " & cboMonedas.ItemData(cboMonedas.ListIndex) & " and saldo > 0 " & varTipoDoc & " ) d " & _
        " order by tipo ", de.cn, adOpenKeyset, adLockReadOnly
    
    If rs.RecordCount > 0 Then
        rs.MoveFirst
        r = 1
        With sprAFavor
            .MaxRows = rs.RecordCount
            
            Do While Not rs.EOF
                .Row = r
                .Col = 1: .Text = rs!tipo
                .Col = 2: .Text = rs!folio
                .Col = 3: .Text = Format(rs!monto, "#,##0.00")
                .Col = 4: .Text = Format(rs!saldo, "#,##0.00")
                
                r = r + 1
                rs.MoveNext
            Loop
        End With
    End If
        
End Sub

Private Sub LlenaCargos()
Dim TotalCargos

    If Trim(txtCliente) = "" Then MsgBox "Indique el cliente", vbCritical, "Mensaje": Exit Sub
    If Trim(txtRazonSocial) = "" Then MsgBox "Indique la razón social", vbCritical, "Mensaje": Exit Sub
    'If Trim(txtConcepto) = "" Then MsgBox "Indique el concepto", vbCritical, "Mensaje": Exit Sub
    If optA.Value = False And optB.Value = False Then MsgBox "Indique el tipo de documentos", vbCritical, "Mensaje": Exit Sub
    If Trim(cboMonedas.Text) = "" Then MsgBox "Indique la moneda", vbCritical, "Mensaje": Exit Sub
    
    Dim varTipoDoc As String
    Dim r As Double
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    sprCargos.MaxRows = 0
    
    If optA Then varTipoDoc = "A"
    If optB Then varTipoDoc = "B"
    
    rs.Open "select * from CargosCli where saldo > 0 and cliente = " & Val(txtCliente) & " and razonsocial = " & Val(txtRazonSocial) & " and tipodoc = '" & varTipoDoc & "' and moneda = " & cboMonedas.ItemData(cboMonedas.ListIndex), de.cn, adOpenKeyset, adLockReadOnly
    TotalCargos = 0
    If rs.RecordCount > 0 Then
        rs.MoveFirst
        r = 1
        With sprCargos
            .MaxRows = rs.RecordCount
            
            Do While Not rs.EOF
                .Row = r
                
                .Col = 1: .Text = rs!foliocargo
                .Col = 2: .Text = rs!Fecha
                .Col = 3: .Text = rs!referencia
                .Col = 4: .Text = rs!OBServaciones
                .Col = 5: .Text = Format(rs!monto, "#,##0.00")
                .Col = 6: .Text = Format(rs!saldo, "#,##0.00")
                TotalCargos = TotalCargos + rs!saldo
                r = r + 1
                rs.MoveNext
            Loop
        End With
    End If
    lblSaldo = Format(TotalCargos, "#,##0.00")
    optA.Enabled = False
    optB.Enabled = False
    cboMonedas.Enabled = False
    
End Sub

Private Sub LlenaMonedas()
    Dim rsMoneda As ADODB.Recordset
    Set rsMoneda = New ADODB.Recordset

    Dim i

    rsMoneda.Open "select * from monedas", de.cn, adOpenKeyset, adLockReadOnly
    cboMonedas.Clear

    With cboMonedas
        If rsMoneda.RecordCount > 0 Then
            rsMoneda.MoveFirst
            Do While Not rsMoneda.EOF
                .AddItem rsMoneda!Moneda
                .ItemData(.NewIndex) = rsMoneda!cvemoneda
                rsMoneda.MoveNext
            Loop
            cboMonedas.ListIndex = 0
        End If
    End With
End Sub

Private Sub btnAjustar_Click()
    varAjustaMonto = True
    txtMonto = lblTotalAbonado
    varAjustaMonto = False
End Sub

Private Sub btnGuardar_Click()
    On Error GoTo error
    
    Dim rs As ADODB.Recordset
    Dim varEfectoConcepto As String
    Dim varTipoDoc As String
    Dim varTrans As Boolean
    Dim r As Double
    Dim varFolCargo As Double
    Dim varAbonoADoc As Double
    Dim varSaldoAnterior As Double
    Dim rsVerificaSaldo As ADODB.Recordset
    
    varTrans = False
    
    Set rs = New ADODB.Recordset
    Set rsVerificaSaldo = New ADODB.Recordset
    
    If Trim(txtCliente) = "" Then MsgBox "Indique el cliente", vbCritical, "Mensaje": txtCliente.SetFocus: Exit Sub
    If Trim(txtRazonSocial) = "" Then MsgBox "Indique la razon social", vbCritical, "Mensaje": txtRazonSocial.SetFocus: Exit Sub
    If Trim(txtConcepto) = "" Then MsgBox "Indique el concepto", vbCritical, "Mensaje": txtConcepto.SetFocus: Exit Sub
    If Val(Format(txtMonto, "#0.00")) <= 0 Then MsgBox "Indique un monto válido", vbCritical, "Mensaje": txtMonto.SetFocus: Exit Sub
    If Trim(cboMonedas.Text) = "" Then MsgBox "Indique una moneda válida", vbCritical, "Mensaje": cboMonedas.SetFocus: Exit Sub
    
    ' valido lo abonoado si es que el concepto es de efecto "Abono"
    rs.Open "select * from conceptoscob where cveconcepto = " & Val(txtConcepto), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount <= 0 Then MsgBox "Error al validar el concepto. Proceso cancelado", vbCritical, "Mensaje": Exit Sub
    varEfectoConcepto = rs!Efecto
    rs.Close

    
    If optA Then varTipoDoc = "A"
    If optB Then varTipoDoc = "B"
    
    If varEfectoConcepto = "Cargo" Then
        de.cn.BeginTrans
        varTrans = True
        
        Dim rsCliente As ADODB.Recordset
        Dim rsVendedor As ADODB.Recordset
        Set rsVendedor = New ADODB.Recordset
        Set rsCliente = New ADODB.Recordset
        
        rsCliente.Open "select * from clientes where cvecliente = " & Val(txtCliente), de.cn, adOpenKeyset, adLockReadOnly
        If rsCliente.RecordCount > 0 Then
            If rsCliente!baja = 1 Then MsgBox "Cliente dado de baja, no se permite capturarle cargos.", vbCritical, "Mensaje": txtCliente = "": Exit Sub
        Else
            MsgBox "Error al validar los datos del cliente.", vbCritical, "Mensaje"
            txtCliente.SetFocus
            Exit Sub
        End If
        
        rsVendedor.Open "select * from clientes where cvecliente = " & Val(txtCliente), de.cn, adOpenKeyset, adLockReadOnly
        If rsVendedor.RecordCount > 0 Then
            If MsgBox("El cliente pertenece actualmente al vendedor  :   " & rsVendedor!vendedor & ".  ¿Desea agregar el cargo a la cartera de este vendedor?", vbQuestion + vbYesNo + vbDefaultButton2, "¡¡ C O N F I R M A C I O N  !!") = vbNo Then
                de.cn.RollbackTrans
                MsgBox "Proceso cancelado", vbExclamation, "Mensaje"
                Exit Sub
            End If
        Else
            MsgBox "No se localiza cliente para validar el vendedor. Proceso cancelado", vbCritical, "Mensaje"
            de.cn.RollbackTrans
            txtCliente.SetFocus
            Exit Sub
        End If
        
        ' obtengo el folio de cargos
        rs.Open "select isnull(max(foliocargo), 0) + 1 as FolioCargo from CargosCli", de.cn, adOpenKeyset, adLockReadOnly
        de.cn.Execute "insert CargosCli values(" & rs!foliocargo & ", " & Val(txtCliente) & ", " & Val(txtRazonSocial) & ", '" & FechaFormatoSQL(dtpFechaMov.Value) & "', " & Val(txtConcepto) & ", '" & Trim(txtReferencia) & "', " & Val(Format(txtMonto, "#0.00")) & ", " & Val(Format(txtMonto, "#0.00")) & ", " & cboMonedas.ItemData(cboMonedas.ListIndex) & ", " & rsVendedor!vendedor & ", '" & varTipoDoc & "', '" & Trim(txtObservaciones) & "', " & varUsuario & ", '" & FechaYHoraServidor & "')"
        de.cn.CommitTrans
        varTrans = False
        
        MsgBox "Datos almacenados correctamente", vbInformation, "Mensaje"
        txtCliente = ""
        txtCliente.SetFocus
    ElseIf varEfectoConcepto = "Abono" Then
        de.cn.BeginTrans
        varTrans = True
        
        ' valido las cantidades del movimiento
        If ValidaAbonado = False Then
            MsgBox "La cantidad abonada es diferente que el monto del abono. Proceso cancelado", vbCritical, "Mensaje"
            de.cn.RollbackTrans
            Exit Sub
        End If
        'aqui valido los abonos del grid
        
        With sprCargos
        
        Dim abonospr
        Dim saldospr
        Dim rn As Integer
        
        For rn = 1 To .MaxRows
            .Col = .MaxCols - 1
            
            .Row = rn
            abonospr = Val(Format(.Text, "#0.00"))
            .Col = .MaxCols - 2
            saldospr = Val(Format(.Text, "#0.00"))
            If abonospr > saldospr Then
                MsgBox "Cuidado el abono " & abonospr & " es mayor que el saldo " & saldospr & " NO SE GUARDARA EL MOVIMIENTO."
                de.cn.RollbackTrans
                Exit Sub
            End If
        Next
        End With
        'fin de validar
        
        
        
        If lblTipoSdoAFavor <> "" Then If Trim(txtFolioSdoAFavor) = "" Then MsgBox "Indique el folio del saldo a favor", vbCritical, "Mensaje": de.cn.RollbackTrans: Exit Sub
        
        '   SI ES UN ABONO CON SALDO A FAVOR, VERIFICO QUE SE USE EL CONCEPTO ADECUADO Y QUE EL SALDO SEA MAYOR A LO QUE SE QUIERE ABONAR
        If rs.State = 1 Then rs.Close
        If lblTipoSdoAFavor = "NC" Then
            rs.Open "select folionc as folio, cliente, moneda, 'NC' as Tipo, monto, saldo, origennc from encncctes where  folionc = " & Val(txtFolioSdoAFavor), de.cn, adOpenKeyset, adLockReadOnly
            If rs.RecordCount > 0 Then
                If rs!cliente <> Val(txtCliente) Then MsgBox "La NC no pertenece al cliente seleccionado. Proceso cancelado.", vbCritical, "Mensahe": Exit Sub
                If rs!Moneda <> cboMonedas.ItemData(cboMonedas.ListIndex) Then MsgBox "La mnoneda inidcada en la NC es diferente a la seleccionada para este movimiento.", vbCritical, "Mensaje": Exit Sub
                
                If rs!origennc = "DEVOLUCION" Then    ' si el origen es devoluciòn se tiene que usar el concepto 9
                    If Val(txtConcepto) <> 9 Then
                        MsgBox "La NC fué generada por una devolución, por lo que el concepto a usar debe ser 'ABONO POR DEVOLUCIÓN'", vbCritical, "Mensaje": lblTipoSdoAFavor = "": txtFolioSdoAFavor = ""
                        de.cn.RollbackTrans
                        Exit Sub
                    End If
                ElseIf rs!origennc = "DESCUENTO" Then     '  si el origen es descuento se tiene que usar el concepto 10
                    If Val(txtConcepto) <> 10 Then
                        MsgBox "La NC fué generada por un descuento, por lo que el concepto a usar debe ser 'ABONO POR DESCUENTO'", vbCritical, "Mensaje": lblTipoSdoAFavor = "": txtFolioSdoAFavor = ""
                        de.cn.RollbackTrans
                        Exit Sub
                    End If
                End If
               
                '   valido que el saldo que queda de la NC sea mayor o igual que lo que se quiere abonar
                If Val(Format(lblTotalAbonado, "#0.00")) > rs!saldo Then
                    MsgBox "El importe del abono supera el saldo de la NC a aplicar." & vbCr & "Saldo de la NC  :   " & Format(rs!saldo, "#,##0.00") & vbCr & "Cantidad deseada a aplicar :   " & Format(lblTotalAbonado, "#,##0.00") & vbCr & "Proceso cancelado", vbCritical, "Mensaje"
                    de.cn.RollbackTrans
                    Exit Sub
                End If
                
                rs.Close
            Else
                MsgBox "No existe NC con el folio indicado", vbCritical, "Mensaje"
                txtFolioSdoAFavor = ""
                de.cn.RollbackTrans
                Exit Sub
            End If
        ElseIf lblTipoSdoAFavor = "Anticipo" Then
            rs.Open "select folioanticipo as folio, 'Anticipo' as Tipo, monto, saldo from AnticiposCtes where cliente = " & Val(txtCliente) & " and moneda = " & cboMonedas.ItemData(cboMonedas.ListIndex) & " and folioanticipo = " & Val(txtFolioSdoAFavor), de.cn, adOpenKeyset, adLockReadOnly
            If rs.RecordCount > 0 Then
                '   valido que el saldo que queda del ANTICIPO sea mayor o igual que lo que se quiere abonar
                If Val(Format(lblTotalAbonado, "#0.00")) > rs!saldo Then
                    MsgBox "El importe del abono supera el saldo del anticipo a aplicar." & vbCr & "Saldo del anticipo  :   " & Format(rs!saldo, "#,##0.00") & vbCr & "Cantidad deseada a aplicar :   " & Format(lblTotalAbonado, "#,##0.00") & vbCr & "Proceso cancelado", vbCritical, "Mensaje"
                    de.cn.RollbackTrans
                    Exit Sub
                End If
            Else
                MsgBox "No existe anticipo con el folio indicado. Proceso cancelado", vbCritical, "Mensaje"
                de.cn.RollbackTrans
                Exit Sub
            End If
            rs.Close
        End If
        
        ' obtengo el folio de los abonos
        rs.Open "select isnull(max(folioabono), 0) + 1 as FolioAbono from AbonosCli", de.cn, adOpenKeyset, adLockReadOnly
        ' INSERTO EL ENCABEZADO DEL ABONO
        de.cn.Execute "insert AbonosCli values(" & rs!folioabono & ", " & Val(txtConcepto) & ", '" & Trim(txtReferencia) & "', " & Val(Format(txtMonto, "#0.00")) & ", '" & Trim(txtObservaciones) & "', '" & FechaFormatoSQL(dtpFechaMov.Value) & "', " & varUsuario & ", '" & FechaYHoraServidor & "')"
        
        ' AFECTO EL SALDO DE LAS NC O EL ANTICIPO
        If lblTipoSdoAFavor = "NC" Then
            de.cn.Execute "update encncctes set saldo = saldo - " & Val(Format(lblTotalAbonado, "#0.00")) & " where folioNC = " & Val(txtFolioSdoAFavor)
            de.cn.Execute "insert DetNCAplicadasCli values(" & Val(txtFolioSdoAFavor) & ", " & rs!folioabono & ", " & Val(Format(lblTotalAbonado, "#0.00")) & ")"
        ElseIf lblTipoSdoAFavor = "Anticipo" Then
            de.cn.Execute "update anticiposctes set saldo = saldo - " & Val(Format(lblTotalAbonado, "#0.00")) & " where folioanticipo = " & Val(txtFolioSdoAFavor)
            de.cn.Execute "insert DetAnticiposAplicadosCli values(" & Val(txtFolioSdoAFavor) & ", " & rs!folioabono & ", " & Val(Format(lblTotalAbonado, "#0.00")) & ")"
        End If
        
        
        With sprCargos
            For r = 1 To .MaxRows
                .Row = r
                .Col = 1: varFolCargo = Val(.Text)  ' folio de cobranza
                .Col = 6: varSaldoAnterior = Val(Format(.Text, "#0.00"))
                .Col = 7: varAbonoADoc = Val(Format(.Text, "#0.00"))    ' abono a documento
                
                If varAbonoADoc > 0 Then    ' SI SE QUIERE HACER ABONO AL DOCUMENTO DEL RENGLÒN ACTUAL
                    ' verifico los datos del documento a abonar
                    If rsVerificaSaldo.State = 1 Then rsVerificaSaldo.Close
                    rsVerificaSaldo.Open "select * from CargosCli where foliocargo = " & varFolCargo, de.cn, adOpenKeyset, adLockReadOnly
                    If rsVerificaSaldo.RecordCount > 0 Then
                        If rsVerificaSaldo!saldo <> varSaldoAnterior Then
                            MsgBox "El cargo con folio   " & varFolCargo & " cambió su saldo misntras se capturaba este abono. Proces cancelado", vbCritical, "Mensaje"
                            de.cn.RollbackTrans
                            Exit Sub
                        End If
                    Else
                        MsgBox "Error al validar los datos del documentos con folio   " & varFolCargo & ". " & vbCr & "Verifique que el cargo exista, o que su salgo siga siendo el mismo desde la última vez que se mostró en este movimiento. " & vbCr & "Proceso cancelado", vbCritical, "Mensaje"
                        de.cn.RollbackTrans
                        Exit Sub
                    End If
                
                    de.cn.Execute "insert AbonosCliDet values(" & rs!folioabono & ", " & varFolCargo & ", " & varSaldoAnterior & ", " & varAbonoADoc & ", " & varSaldoAnterior - varAbonoADoc & " )"
                    de.cn.Execute "update CargosCli set saldo = saldo - " & varAbonoADoc & " where foliocargo = " & varFolCargo
                End If
            Next
        End With
        
        de.cn.CommitTrans
        varTrans = False
        MsgBox "Abono aplicado correctamente", vbInformation, "Mensaje"
        txtCliente = ""
        txtCliente.SetFocus
    End If
    
    Exit Sub
    
error:
    If varTrans Then de.cn.RollbackTrans
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnNuevo_Click()
    txtCliente = ""
    lblSaldo = "0.00"
    optA.Enabled = True
    optB.Enabled = True
    cboMonedas.Enabled = True
    
    txtCliente.SetFocus
End Sub

Private Sub btnSalir_Click()
    Unload Me
End Sub

Private Sub Form_Load()
    On Error GoTo error
    LlenaMonedas
    dtpFechaMov.Value = Date
    varAjustaMonto = False
    lblSaldo = "0.00"
    'Me.Height = 3800
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub Form_Resize()
    On Error Resume Next
    Me.Top = (Screen.Height - Me.Height) / 2
End Sub

Private Sub optA_Click()
    btnNuevo_Click
End Sub

Private Sub optB_Click()
    btnNuevo_Click
End Sub

Private Sub sprAFavor_Click(ByVal Col As Long, ByVal Row As Long)
    With sprAFavor
        If .MaxRows > 0 Then
            If Col = .MaxCols Then
                If txtConcepto = "" Then MsgBox "Indique el concepto", vbCritical, "Mensaje": txtConcepto.SetFocus: Exit Sub
                If Val(txtConcepto) <> 9 Then
                        MsgBox "La NC fué generada por una devolución, por lo que el concepto a usar debe ser 'ABONO POR DEVOLUCIÓN'", vbCritical, "Mensaje": lblTipoSdoAFavor = "": txtFolioSdoAFavor = ""
                        txtConcepto = ""
                        lblConcepto = ""
                        txtConcepto.SetFocus
                        Exit Sub
                    End If
                ' valido el efecto del concepto y solo permitir usar el gris cuando el concepto sea de abono
                Dim rs As ADODB.Recordset
                Set rs = New ADODB.Recordset
                
                rs.Open "select * from conceptoscob where cveconcepto = " & Val(txtConcepto), de.cn, adOpenKeyset, adLockReadOnly
                If rs.RecordCount > 0 Then
                    If rs!Efecto <> "Abono" Then
                        MsgBox "El concepto no es de abono, no se permite este proceso", vbCritical, "Mensaje"
                        txtConcepto.SetFocus
                        Exit Sub
                    End If
                Else
                    MsgBox "No existe concepto con la clave indicada", vbCritical, "Mensaje"
                    txtConcepto = ""
                    txtConcepto.SetFocus
                    Exit Sub
                End If
                            
                lblTipoSdoAFavor.Visible = True
                txtFolioSdoAFavor.Visible = True
                
                .Row = Row
                
                .Col = 1: lblTipoSdoAFavor = Trim(.Text)
                .Col = 2: txtFolioSdoAFavor = Val(.Text)
                txtFolioSdoAFavor_Validate True
            End If
        End If
    End With
End Sub

Private Sub sprCargos_Click(ByVal Col As Long, ByVal Row As Long)
    On Error GoTo error
    

    With sprCargos
        .Col = Col
        .Row = Row
        
        If .MaxRows <= 0 Then Exit Sub
        
        If Col = .MaxCols Then    ' SI SE DA CLICK EN LA ÙLTIMA COLUMNA
            
            If txtConcepto = "" Then MsgBox "Indique el concepto", vbCritical, "Mensaje": txtConcepto.SetFocus: Exit Sub
            
            ' valido el efecto del concepto y solo permitir usar el gris cuando el concepto sea de abono
            Dim rs As ADODB.Recordset
            Set rs = New ADODB.Recordset
            
            rs.Open "select * from conceptoscob where cveconcepto = " & Val(txtConcepto), de.cn, adOpenKeyset, adLockReadOnly
            If rs.RecordCount > 0 Then
                If rs!Efecto <> "Abono" Then
                    MsgBox "El concepto no es de abono, no se permite este proceso", vbCritical, "Mensaje"
                    txtConcepto.SetFocus
                    Exit Sub
                End If
            Else
                MsgBox "No existe concepto con la clave indicada", vbCritical, "Mensaje"
                txtConcepto = ""
                txtConcepto.SetFocus
                Exit Sub
            End If
    
            ' cancela el abono
            If .TypeButtonText = "Cancelar" Then
                .Col = .MaxCols - 1: .Text = ""
                
                .Col = .MaxCols
                .TypeButtonText = "Pagar"
                .TypeButtonTextColor = vbBlack
                txtObservaciones.SetFocus
                SumaAbonado
                LlenaReferencia
                Exit Sub
            End If
        
            ' para pagar el documento
            If .TypeButtonText = "Pagar" Then
                If Val(Format(lblPorAbonar, "#0.00")) <= 0 Then MsgBox "Cantidad de abono superada", vbCritical, "Mensaje": txtObservaciones.SetFocus: Exit Sub
                
                Dim varSaldo As Double
                Dim varPorAbonar As Double
                
                .Col = .MaxCols - 2: varSaldo = Val(Format(.Text, "#0.00"))
                
                varPorAbonar = Val(Format(lblPorAbonar, "#0.00"))
                
                .Col = 7
                
                If varSaldo > varPorAbonar Then
                    '.Col = .MaxCols - 1: .Text = Format(varPorAbonar, "#,##0.00")
                    .Text = varPorAbonar
                Else
                    .Text = varSaldo
                End If
                
                .Col = .MaxCols
                .TypeButtonTextColor = vbRed
                .TypeButtonText = "Cancelar"
                'txtObservaciones.SetFocus
                SumaAbonado
                LlenaReferencia
                txtObservaciones.SetFocus
                Exit Sub
            End If
        End If
    End With

    txtObservaciones.SetFocus
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub sprCargos_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    
    If txtConcepto = "" Then MsgBox "Indique el concepto", vbCritical, "Mensaje": txtConcepto.SetFocus: Exit Sub
            
    ' valido el efecto del concepto y solo permitir usar el gris cuando el concepto sea de abono
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select * from conceptoscob where cveconcepto = " & Val(txtConcepto), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        If rs!Efecto <> "Abono" Then
            MsgBox "El concepto no es de abono, no se permite este proceso", vbCritical, "Mensaje"
            txtConcepto.SetFocus
            KeyAscii = 13
            Exit Sub
        End If
    Else
        MsgBox "No existe concepto con la clave indicada", vbCritical, "Mensaje"
        txtConcepto = ""
        txtConcepto.SetFocus
        KeyAscii = 0
        Exit Sub
    End If
            
    'If KeyAscii = 13 Then SumaAbonado: Exit Sub
    SumaAbonado
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub sprCargos_LostFocus()
    On Error GoTo error
    SumaAbonado
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtCliente_Change()
    lblCliente = ""
    txtRazonSocial = ""
    sprCargos.MaxRows = 0
    sprAFavor.MaxRows = 0
    SumaAbonado
    lblSaldo = "0.00"
    txtConcepto = ""
    txtMonto = ""
    txtObservaciones = ""
    txtReferencia = ""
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
        txtRazonSocial.SetFocus
        Exit Sub
    End If

    ValidaSoloNumero KeyAscii
    Exit Sub

error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtCliente_Validate(Cancel As Boolean)
    On Error GoTo error
    If Trim(txtCliente) = "" Then Exit Sub

    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset

    rs.Open "select * from clientes where cveCliente = " & Val(txtCliente), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtCliente = rs!cvecliente
        lblCliente = rs!cliente
        
        LlenaSaldosAFavor
    Else
        MsgBox "No existe cliente con esta clave", vbCritical, "Mensaje"
        txtCliente = ""
    End If
    Exit Sub

error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtConcepto_Change()
    On Error GoTo error
    Dim r As Integer
    
    lblConcepto = ""

    With sprCargos
        If .MaxRows > 0 Then
            For r = 1 To .MaxRows
                .Row = r
                .Col = 7: .Text = ""
                .Col = .MaxCols
                .TypeButtonText = "Pagar"
                .TypeButtonTextColor = vbBlack
            Next
        End If
    End With
    
    txtReferencia = ""
    SumaAbonado
    txtFolioSdoAFavor = ""
    lblTipoSdoAFavor = ""
    lblTipoSdoAFavor.Visible = False
    txtFolioSdoAFavor.Visible = False

    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtConcepto_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If KeyAscii = 13 Then
        If Trim(txtConcepto) = "" Then
            varAyudaCatalogo = "ConceptosCob"
            frmAyudaCatalogos.Show 1
            txtConcepto = varcveAyuda
        End If

        txtConcepto_Validate True
        If Trim(txtConcepto) <> "" Then txtMonto.SetFocus
        Exit Sub
    End If

    ValidaSoloEntero KeyAscii
    Exit Sub

error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtConcepto_Validate(Cancel As Boolean)
    On Error GoTo error
    
    If Trim(txtConcepto) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select * from conceptoscob where cveconcepto = " & Val(txtConcepto), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtConcepto = rs!cveconcepto
        lblConcepto = rs!Concepto
        
        If rs!Efecto = "Abono" Then
            'Me.Height = 9360
            lblTotalAbonado.Visible = True
            lblEtiqTotAbonado.Visible = True
'            sprCargos.MaxRows = 0
'            sprAFavor.MaxRows = 0
'            sprCargos.Visible = True
'            sprAFavor.Visible = True
'
'            LlenaCargos
'            LlenaSaldosAFavor
        Else
'            Me.Height = 3800
            lblTotalAbonado.Visible = False
            lblEtiqTotAbonado.Visible = False
'            sprCargos.MaxRows = 0
'            sprAFavor.MaxRows = 0
'            sprCargos.Visible = False
'            sprAFavor.Visible = False
        End If
    Else
        MsgBox "No existe concepto con la clave indicada", vbCritical, "Mensaje"
        txtConcepto = ""
        txtConcepto.SetFocus
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtFolioSdoAFavor_Change()
    Dim r As Integer
    
    txtMonto = ""
    With sprCargos
        If .MaxRows > 0 Then
            For r = 1 To .MaxRows
                .Col = .MaxCols - 1
                .Row = r: .Text = ""
            Next
        End If
    End With
    
    SumaAbonado
End Sub

Private Sub txtFolioSdoAFavor_Validate(Cancel As Boolean)
    If Trim(txtFolioSdoAFavor) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    If lblTipoSdoAFavor = "NC" Then
        rs.Open "select folionc as folio, 'NC' as Tipo, monto, saldo, origennc from encncctes where cliente = " & Val(txtCliente) & " and moneda = " & cboMonedas.ItemData(cboMonedas.ListIndex) & " and folionc = " & Val(txtFolioSdoAFavor), de.cn, adOpenKeyset, adLockReadOnly
        If rs.RecordCount > 0 Then
            If rs!origennc = "Devolución de cliente" Then
                If Val(txtConcepto) <> 9 Then
                    MsgBox "La NC fué generada por una devolución, por lo que el concepto a usar debe ser 'ABONO POR DEVOLUCIÓN'", vbCritical, "Mensaje"
                    lblTipoSdoAFavor = ""
                    txtFolioSdoAFavor = ""
                    lblTipoSdoAFavor.Visible = False
                    txtFolioSdoAFavor.Visible = False
                    Exit Sub
                End If
            ElseIf rs!origennc = "DESCUENTO" Then
                If Val(txtConcepto) <> 10 Then
                    MsgBox "La NC fué generada por un descuento, por lo que el concepto a usar debe ser 'ABONO POR DESCUENTO'", vbCritical, "Mensaje"
                    lblTipoSdoAFavor = ""
                    txtFolioSdoAFavor = ""
                    lblTipoSdoAFavor.Visible = False
                    txtFolioSdoAFavor.Visible = False
                    Exit Sub
                End If
            End If
            
            lblTipoSdoAFavor.Visible = True
            txtFolioSdoAFavor.Visible = True
            
            lblTipoSdoAFavor = rs!tipo
            txtFolioSdoAFavor = rs!folio
            txtMonto = Format(rs!saldo, "#,##0.00")
        Else
            MsgBox "No existe NC con el folio indicado", vbCritical, "Mensaje"
            txtFolioSdoAFavor = ""
            lblTipoSdoAFavor.Visible = False
            txtFolioSdoAFavor.Visible = False
        End If
    ElseIf lblTipoSdoAFavor = "Anticipo" Then
        rs.Open "select folioanticipo as folio, 'Anticipo' as Tipo, monto, saldo from AnticiposCtes where cliente = " & Val(txtCliente) & " and moneda = " & cboMonedas.ItemData(cboMonedas.ListIndex), de.cn, adOpenKeyset, adLockReadOnly
        If rs.RecordCount > 0 Then
            lblTipoSdoAFavor.Visible = True
            txtFolioSdoAFavor.Visible = True
    
            lblTipoSdoAFavor = rs!tipo
            txtFolioSdoAFavor = rs!folio
            txtMonto = Format(rs!saldo, "#,##0.00")
        Else
            MsgBox "No existe anticipo con el folio indicado", vbCritical, "Mensaje"
            txtFolioSdoAFavor = ""
            lblTipoSdoAFavor.Visible = False
            txtFolioSdoAFavor.Visible = False
        End If
    End If
End Sub

Private Sub txtMonto_Change()
    On Error GoTo error
    Dim r As Integer
    
    If varAjustaMonto = False Then VaciaCantidadesAbonadas
    
    SumaAbonado
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtMonto_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtMonto = Format(txtMonto, "#,##0.00"): txtObservaciones.SetFocus: Exit Sub
    
    ' Cuando el concepto es abono por devolución no se debe permitir que el usuario edite el monto del abono, lo tiene que seleccionar del grid de saldos a favor
    If Val(txtConcepto) = 9 Then MsgBox "El concepto de abono es por devolución, no se permite indicar la cantidad manualmente", vbCritical, "Mensaje": KeyAscii = 0: Exit Sub
    
    ValidaSoloNumero KeyAscii
    ValidaDoblePunto txtMonto, KeyAscii
End Sub

Private Sub txtMonto_Validate(Cancel As Boolean)
    On Error GoTo error
    SumaAbonado
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtObservaciones_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtReferencia.SetFocus: Exit Sub
End Sub

Private Sub txtRazonSocial_Change()
    On Error GoTo error
    lblRazonSocial = ""
    
    sprCargos.MaxRows = 0
    SumaAbonado
    lblSaldo = "0.00"
    txtConcepto = ""
    txtMonto = ""
    txtObservaciones = ""
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtRazonSocial_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If KeyAscii = 13 Then
        If Trim(txtCliente) = "" Then MsgBox "Indique el cliente", vbCritical, "Mensaje": txtRazonSocial = "": txtCliente.SetFocus: Exit Sub
        
        If Trim(txtRazonSocial) = "" Then
            If Trim(txtCliente) = "" Then MsgBox "Indique el cliente", vbCritical, "Mensaje": Exit Sub

            varAyudaCatalogo = "RazonSocial"
            varAyudaFiltro = Val(txtCliente)
            frmAyudaCatalogos.Show 1
            txtRazonSocial = varcveAyuda
        End If

        txtRazonSocial_Validate True
        txtConcepto.SetFocus
        Exit Sub
    End If

    ValidaSoloEntero KeyAscii
    Exit Sub

error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtRazonSocial_Validate(Cancel As Boolean)
    On Error GoTo error
    
    If Trim(txtRazonSocial) = "" Then Exit Sub
    If Trim(txtCliente) = "" Then MsgBox "Indique el cliente", vbCritical, "Mensaje": txtRazonSocial = "": txtCliente.SetFocus: Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset

    rs.Open "select * from razonessociales where cliente = " & Val(txtCliente) & " and cverazonsocial = " & Val(txtRazonSocial), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        lblRazonSocial = rs!RazonSocial
        
        LlenaCargos
        LlenaSaldosAFavor
    Else
        MsgBox "No existe registro con los parámetros indicados", vbCritical, "Mensaje"
        txtRazonSocial = ""
    End If
    Exit Sub

error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

