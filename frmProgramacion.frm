VERSION 5.00
Object = "{F856EC8B-F03C-4515-BDC6-64CBD617566A}#8.0#0"; "fpSPR80.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmProgramacion 
   BackColor       =   &H00BF6624&
   Caption         =   "Programación"
   ClientHeight    =   10215
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   16125
   LinkTopic       =   "Form1"
   ScaleHeight     =   10215
   ScaleWidth      =   16125
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton btnCancelarSeleccion 
      BackColor       =   &H00FFFFFF&
      Cancel          =   -1  'True
      Caption         =   "Cancelar Selección"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   510
      Left            =   14400
      Style           =   1  'Graphical
      TabIndex        =   27
      Top             =   1050
      Width           =   1110
   End
   Begin VB.CommandButton btnSeleccionar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Enviar Selección"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   510
      Left            =   13275
      Style           =   1  'Graphical
      TabIndex        =   26
      Top             =   1050
      Width           =   1110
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
      Height          =   960
      Left            =   7425
      TabIndex        =   19
      Top             =   675
      Width           =   3720
      Begin VB.TextBox txtAño 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   2475
         MaxLength       =   6
         TabIndex        =   21
         Top             =   150
         Width           =   945
      End
      Begin VB.TextBox txtSemana 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   2475
         MaxLength       =   6
         TabIndex        =   20
         Top             =   495
         Width           =   945
      End
      Begin MSComCtl2.DTPicker dtpFProduccion 
         Height          =   315
         Left            =   150
         TabIndex        =   24
         Top             =   525
         Width           =   1365
         _ExtentX        =   2408
         _ExtentY        =   556
         _Version        =   393216
         Format          =   70844417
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
         TabIndex        =   25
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
         TabIndex        =   23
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
         TabIndex        =   22
         Top             =   555
         Width           =   825
      End
   End
   Begin VB.CommandButton btnSalir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Salir"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   13200
      Picture         =   "frmProgramacion.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   18
      Top             =   225
      Width           =   735
   End
   Begin VB.CommandButton btnMostrar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Mostrar"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   4050
      Picture         =   "frmProgramacion.frx":051B
      Style           =   1  'Graphical
      TabIndex        =   17
      Top             =   825
      Width           =   735
   End
   Begin VB.TextBox txtPedido 
      Alignment       =   2  'Center
      Height          =   315
      Left            =   975
      TabIndex        =   3
      Top             =   525
      Width           =   1215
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
      TabIndex        =   13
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
         Format          =   70844417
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
         Format          =   70844417
         CurrentDate     =   42185
      End
      Begin VB.Label Label2 
         BackStyle       =   0  'Transparent
         Caption         =   "del"
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   135
         TabIndex        =   15
         Top             =   360
         Width           =   375
      End
      Begin VB.Label Label3 
         BackStyle       =   0  'Transparent
         Caption         =   "al"
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   1935
         TabIndex        =   14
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
      Caption         =   "Imp. Pre-Programación"
      Height          =   555
      Left            =   11415
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   450
      Width           =   1755
   End
   Begin VB.CommandButton btnEnviaAProgramacion 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Enviar a programación"
      Height          =   555
      Left            =   11415
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   1050
      Width           =   1755
   End
   Begin FPSpreadADO.fpSpread sprDisp 
      Height          =   3870
      Left            =   120
      TabIndex        =   6
      Top             =   1665
      Width           =   15690
      _Version        =   524288
      _ExtentX        =   27675
      _ExtentY        =   6826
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
      MaxCols         =   15
      MaxRows         =   1
      SpreadDesigner  =   "frmProgramacion.frx":0978
   End
   Begin FPSpreadADO.fpSpread sprSel 
      Height          =   4245
      Left            =   150
      TabIndex        =   28
      Top             =   5625
      Width           =   15690
      _Version        =   524288
      _ExtentX        =   27675
      _ExtentY        =   7488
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
      MaxCols         =   16
      MaxRows         =   1
      SpreadDesigner  =   "frmProgramacion.frx":1131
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
      TabIndex        =   16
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
      Left            =   10410
      TabIndex        =   12
      Top             =   120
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
      Left            =   9390
      TabIndex        =   11
      Top             =   120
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
      Left            =   10410
      TabIndex        =   10
      Top             =   405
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
      Left            =   9390
      TabIndex        =   9
      Top             =   405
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
      TabIndex        =   8
      Top             =   180
      Width           =   675
   End
   Begin VB.Label lblCliente 
      BackStyle       =   0  'Transparent
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   2325
      TabIndex        =   7
      Top             =   180
      Width           =   5505
   End
End
Attribute VB_Name = "frmProgramacion"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub CalculaSemanayAño()
    Dim varSemana As Integer
    
    txtSemana = Format(dtpFProduccion.Value, "WW")
    txtAño = Format(dtpFProduccion.Value, "yyyy")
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
    Set rs = New ADODB.Recordset
    Dim r As Double
    Dim varFiltro As String
    
    sprDisp.MaxRows = 0
    sprSel.MaxRows = 0
    
    
    If Val(txtPedido) > 0 Then  ' si se quiere filtrar por pedido no se considera entonces el rango de fechas ni el filtro del cliente
        varFiltro = varFiltro & " and dp.pedido = " & Val(txtPedido)
    Else
        ' PARA SQL
        varFiltro = " and (ep.FEntrega >= '" & FechaFormatoSQL(dtpFEntDel.Value) & "' and ep.FEntrega <= '" & FechaFormatoSQL(dtpFEntAl.Value) & "')"
        ' PARA ACCES
        'varFiltro = " and (e.fentrega >= DATEVALUE('" & dtpFEntDel.Value & "') and e.fentrega <= DATEVALUE('" & dtpFEntAl.Value & "'))"
        If Trim(txtCliente) <> "" Then varFiltro = varFiltro & " and c.cvecliente = " & Val(txtCliente)
    End If
    
    rs.Open "select  c.cvecliente, c.Cliente, rs.cveRazonSocial, rs.RazonSocial, dp.pedido, dp.Renglon, DP.PRODUCTO, e.cveEstilo, e.estilo, " & _
        "cr.cveCorrida, cr.Corrida, cb.cveCombinacion, cb.Combinacion, dp.TotPrsRen, dp.PedCte, ep.FEntrega, ep.Observaciones, dp.obsren  " & _
        "from detpedidos dp " & _
        "inner join EncPedidos ep on dp.Pedido = ep.Pedido " & _
        "left join RazonesSociales rs on ep.Cliente = rs.Cliente and ep.RazonSocial = rs.cveRazonSocial " & _
        "left join Clientes c on ep.Cliente = c.cveCliente " & _
        "inner join Productos p on dp.Producto = p.cveProducto " & _
        "left join Estilos e on p.Estilo = e.cveEstilo " & _
        "left join Corridas cr on p.Corrida = cr.cveCorrida " & _
        "left join Combinaciones cb on p.Combinacion = cb.cveCombinacion " & _
        "where  dp.estatus = 'A' and ep.estatus = 'A' and dp.lotificado <> 'SI' and dp.loteTemp = 0 and prelotificado = 'NO'" & varFiltro & _
        " order by Dp.PEDIDO, Dp.RENGLON ", de.cn, adOpenKeyset, adLockReadOnly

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
                .Col = 12: .Text = rs!PedCte
                .Col = 13: .Text = rs!FEntrega
                .Col = 15: .Text = rs!obsren
                r = r + 1
                rs.MoveNext
            Loop
            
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
    
    If Val(txtPedido) > 0 Then
        varFiltro = varFiltro & " and dp.pedido = " & Val(txtPedido)
    Else
        ' PARA SQL
        varFiltro = " and (ep.fentrega >= '" & FechaFormatoSQL(dtpFEntDel.Value) & "' and ep.fentrega <= '" & FechaFormatoSQL(dtpFEntAl.Value) & "')"
        ' PARA ACCES
        'varFiltro = " and (e.fentrega >= DATEVALUE('" & dtpFEntDel.Value & "') and e.fentrega <= DATEVALUE('" & dtpFEntAl.Value & "'))"
    End If
    
    If Trim(txtCliente) <> "" Then varFiltro = varFiltro & " and ep.cliente = '" & Trim(txtCliente) & "'"
    
    rs.Open "select  dp.LoteTemp, c.cvecliente, c.Cliente, rs.cveRazonSocial, rs.RazonSocial, dp.pedido, dp.Renglon, DP.PRODUCTO, e.cveEstilo, e.estilo, " & _
        "cr.cveCorrida, cr.Corrida, cb.cveCombinacion, cb.Combinacion, dp.TotPrsRen, dp.PedCte, ep.FEntrega, ep.Observaciones, dp.obsren  " & _
        "from detpedidos dp " & _
        "inner join EncPedidos ep on dp.Pedido = ep.Pedido " & _
        "left join RazonesSociales rs on ep.Cliente = rs.Cliente and ep.RazonSocial = rs.cveRazonSocial " & _
        "left join Clientes c on ep.Cliente = c.cveCliente " & _
        "inner join Productos p on dp.Producto = p.cveProducto " & _
        "left join Estilos e on p.Estilo = e.cveEstilo " & _
        "left join Corridas cr on p.Corrida = cr.cveCorrida " & _
        "left join Combinaciones cb on p.Combinacion = cb.cveCombinacion " & _
        "where  dp.estatus = 'A' and ep.estatus = 'A' and dp.lotificado = 'NO' and dp.loteTemp > 0 and prelotificado = 'SI' " & varFiltro & _
        " order by dp.PEDIDO, dp.RENGLON ", de.cn, adOpenKeyset, adLockReadOnly
        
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
                .Col = 7: .Text = rs!renglon
                .Col = 8: .Text = rs!producto
                .Col = 9: .Text = rs!Estilo
                .Col = 10: .Text = rs!Corrida
                .Col = 11: .Text = rs!Combinacion
                .Col = 12: .Text = rs!totprsren
                .Col = 13: .Text = rs!PedCte
                .Col = 14: .Text = rs!FEntrega
                .Col = 16: .Text = rs!obsren
                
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



Private Sub btnCancelarSeleccion_Click()
    On Error GoTo error
    
    ' busco el lote que sigue, ya sea de la tabla de folios o busco el máximo de la tabla de programash
    
    Dim varTrans As Boolean
    
    Dim rsPed As ADODB.Recordset
    Dim rsDetPed As ADODB.Recordset


    Set rsPed = New ADODB.Recordset
    Set rsDetPed = New ADODB.Recordset

    Dim varPedido As Double
    Dim varPrograma As Double
    Dim varRen As Integer
    Dim varRenglon As String
    Dim r As Double
    
    de.cn.BeginTrans
    varTrans = True
    
    With sprSel
        For r = .SelBlockRow To .SelBlockRow2
            .Row = r
            
            .Col = 6: varPedido = Val(.Text)
            .Col = 7: varRen = Val(.Text)
            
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
            
            ' valido el detalle del pedido
            If rsDetPed.State = 1 Then rsDetPed.Close
            rsDetPed.Open "select * from detpedidos where pedido = " & varPedido & " and renglon = " & varRen, de.cn, adOpenKeyset, adLockReadOnly
            If rsDetPed.RecordCount > 0 Then
                ' verifico que no hayan cancelado el renglón de pedido
                If rsDetPed!Estatus <> "A" Then
                    MsgBox "Renglón de pedido con estatus diferente a activo. Verifique estatus.", vbCritical, "Mensaje"
                    de.cn.RollbackTrans
                    Exit Sub
                End If
                
                If rsDetPed!lotificado = "SI" Then
                    MsgBox "Renglón ya lotificado, no se permite su modificación. Proceso cancelado.", vbCritical, "Mensaje"
                    de.cn.RollbackTrans
                    Exit Sub
                End If
            End If

            de.cn.Execute "update detpedidos set lotetemp = 0, Prelotificado = 'NO' where pedido = " & varPedido & " and renglon = " & varRen
            'varLoteTemp = varLoteTemp + 1
        Next
        
        de.cn.CommitTrans
        varTrans = False
        
        LlenaDisponibles
        LlenaSeleccionados
        SumaParesDisp
        SumaParesSel
    End With
    Exit Sub
    
error:
    If varTrans Then de.cn.RollbackTrans
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnEnviaAProgramacion_Click()
    On Error GoTo error
    Dim rs As ADODB.Recordset
    Dim rsDetPed As ADODB.Recordset
    
    Set rs = New ADODB.Recordset
    Set rsDetPed = New ADODB.Recordset
    
    Dim varParesLote As Double
    Dim varTrans As Boolean
    Dim varLote As Double
    Dim varPedido As Double
    Dim varRenPed As Double
    Dim varPrograma As Double
    
    
    Dim r As Double
    
    varTrans = False
    
    If Len(Trim(txtAño)) <> 4 Then MsgBox "Longitud del año inválida. Proceso cancelado", vbCritical, "Mensaje": Exit Sub
    If Val(txtSemana) < 1 Then MsgBox "La semana minima permirida es 1. Proceso cancelado", vbCritical, "Mensaje": Exit Sub
    
    If MsgBox("¿Desea Generar la lotificación?", vbQuestion + vbYesNo + vbDefaultButton2, "¡¡C O N F I R M A C I Ó N") = vbNo Then Exit Sub
    If Val(txtAño) < 2000 Or Val(txtAño) > 3000 Then MsgBox "Año no permitido", vbCritical, "Mensaje": Exit Sub
    
    If Val(txtAño) < AñoServidor Then MsgBox "El año debe ser mayor o igual a  " & AñoServidor & ". Proceso cancelado", vbCritical, "Mensaje": Exit Sub
    If Val(txtSemana) < SemanaServidor Then MsgBox "La semana debe ser mayor o igual a  " & SemanaServidor & ". Proceso cancelado", vbCritical, "Mensaje": Exit Sub
    
    If MsgBox("Confirme que desea generar los lotes para el " & vbCr & vbCr & "Año   " & Val(txtAño) & vbCr & "Semana   " & Val(txtSemana) & vbCr & "Inicio de producción  :   " & dtpFProduccion.Value, vbQuestion + vbYesNo + vbDefaultButton2, "¡¡  C O N F I R M A C I O N  !!") = vbNo Then Exit Sub
    
    de.cn.BeginTrans
    varTrans = True
    
    ' refresco la información que está en pantalla por si acaso algún otro usuario abrió este mismo módulo y ya hizo cambios.
    LlenaDisponibles
    LlenaSeleccionados
    
    SumaParesDisp
    SumaParesSel
    
    With sprSel
        If .MaxRows <= 0 Then MsgBox "No existen datos seleccionados para lotificar", vbCritical, "Mensaje": de.cn.RollbackTrans: Exit Sub
        
        ' busco el lote que sigue
        rs.Open "select isnull(max(lote), 0) as Lote from lotes where año = " & Val(txtAño), de.cn, adOpenKeyset, adLockReadOnly
        If rs.RecordCount > 0 Then
            If rs!LOTE = 0 Then
                varLote = Right(Trim(txtAño), 2) & Format(1, "0000#")
            Else
                varLote = rs!LOTE + 1
            End If
        Else
            ' si no hay lotes del año seleccionado
            varLote = Right(Trim(txtAño), 2) & Format(1, "0000#")
        End If
        rs.Close
        
        ' Busco el Programa
        rs.Open "select isnull(max(programa), 0) + 1 as Programa from lotes", de.cn, adOpenKeyset, adLockReadOnly
        varPrograma = rs!Programa
        
        
        For r = 1 To .MaxRows
            .Row = r
            .Col = 6: varPedido = Val(.Text)
            .Col = 7: varRenPed = Val(.Text)
            
            ' valido el encabezado del pedido
            If rs.State = 1 Then rs.Close
            rs.Open "select * from encpedidos where pedido = " & varPedido, de.cn, adOpenKeyset, adLockReadOnly
            If rs.RecordCount > 0 Then
                If rs!Estatus <> "A" Then MsgBox "Pedido   " & rs!pedido & "   con estatus diferente a activo. Proceso cancelado"
            Else
                MsgBox "No se localiza el pedido   " & varPedido & ".  Proceso cancelado", vbCritical, "Mensaje": de.cn.RollbackTrans: Exit Sub
            End If

            ' valido el detalle del pedido
            If rsDetPed.State = 1 Then rsDetPed.Close
            rsDetPed.Open "select * from detpedidos where pedido = " & varPedido & " and renglon = " & varRenPed, de.cn, adOpenKeyset, adLockReadOnly
            If rsDetPed.RecordCount > 0 Then
                If rsDetPed!Estatus <> "A" Then MsgBox "Renglón  " & varRenPed & "  del pedido  " & varPedido & "  tiene estatus diferente a activo. No se permite su programación.", vbCritical, "Mensaje": de.cn.RollbackTrans: Exit Sub
                If rsDetPed!lotificado = "SI" Then MsgBox "El renglón   " & rsDetPed!renglo & "   del pedido   " & rsDetPed!pedido & "   ya se lotificó con anterioridad. Proceso cancelado", vbCritical, "Mensaje": de.cn.RollbackTrans: Exit Sub
                
                varParesLote = rsDetPed!totprsren
            Else
                MsgBox "Error al localizar el detalle del pedido  " & varPedido & "  renglón  " & varRenPed & " . Proceso cancelado.", vbCritical, "Mensaje": de.cn.RollbackTrans: Exit Sub
            End If
            
'            If rs.State = 1 Then rs.Close
'            rs.Open "select * from detpedidos where pedido = " & varPedido & " and renglon = " & varRenPed, de.cn, adOpenKeyset, adLockReadOnly
'            If rs.RecordCount > 0 Then
'                If rs!estatus <> "A" Then MsgBox "El estatus del renglón   " & rs!renglon & "  del pedido   " & rs!PEDIDO & "  es diferente a activo.  Proceso cancelado", vbCritical, "Mensaje": de.cn.RollbackTrans: Exit Sub
'                If rs!lotificado = "SI" Then MsgBox "El renglón   " & rs!renglo & "   del pedido   " & rs!PEDIDO & "   ya se lotificó con anterioridad. Proceso cancelado", vbCritical, "Mensaje": de.cn.RollbackTrans: Exit Sub
'
'                varParesLote = rs!totprsren
'            Else
'                MsgBox "No se localiza el renglon   " & varRenPed & "   del pedido   " & varPedido & ".  Proceso cancelado.", vbCritical, "Mensaje": de.cn.RollbackTrans: Exit Sub
'            End If
            
            ' si el consecutivo del lote rebasa los 99999 ya no se permite continuar, tendrán que programarlo en el siguente año
            If Right(varLote, 5) > 99999 Then MsgBox "Se ha superado la cantidad de lotes permitidos por año, debe lotificarlos con el año siguiente. Prceso cancelado", vbCritical, "Mensaje": de.cn.RollbackTrans: Exit Sub
            
            de.cn.Execute "insert lotes values (" & Val(txtAño) & ", " & Val(txtSemana) & " ," & varPrograma & ", " & varLote & ", " & varPedido & ", " & varRenPed & ", 'A', '" & FechaServidor & "', '" & FechaFormatoSQL(dtpFProduccion.Value) & "', " & rsDetPed!p10 & ", " & rsDetPed!p105 & ", " & rsDetPed!p11 & ", " & rsDetPed!p115 & ", " & rsDetPed!p12 & ", " & rsDetPed!p125 & ", " & rsDetPed!p13 & ", " & rsDetPed!p135 & ", " & rsDetPed!p14 & ", " & rsDetPed!p145 & ", " & rsDetPed!p15 & ", " & rsDetPed!p155 & ", " & rsDetPed!p16 & ", " & rsDetPed!p165 & ", " & rsDetPed!p17 & ", " & rsDetPed!p175 & ", " & rsDetPed!p18 & ", " & rsDetPed!p185 & ", " & rsDetPed!p19 & ", " & rsDetPed!p195 & ", " & _
                rsDetPed!p20 & ", " & rsDetPed!p205 & ", " & rsDetPed!p21 & ", " & rsDetPed!p215 & ", " & rsDetPed!p22 & ", " & rsDetPed!p225 & ", " & rsDetPed!p23 & ", " & rsDetPed!p235 & ", " & rsDetPed!p24 & ", " & rsDetPed!p245 & ", " & rsDetPed!p25 & ", " & rsDetPed!p255 & ", " & rsDetPed!p26 & ", " & rsDetPed!p265 & ", " & rsDetPed!p27 & ", " & rsDetPed!p275 & ", " & rsDetPed!p28 & ", " & rsDetPed!p285 & ", " & rsDetPed!p29 & ", " & rsDetPed!p295 & ", " & rsDetPed!p30 & ", " & rsDetPed!p305 & ", " & rsDetPed!p31 & ", " & rsDetPed!p315 & ", " & varParesLote & ", " & varParesLote & ", 'NO', " & varUsuario & ", '" & FechaYHoraServidor & "', 0, '20010101')"
                
            de.cn.Execute "update detpedidos  set lotificado = 'SI' where pedido = " & varPedido & " and renglon = " & varRenPed
            varLote = varLote + 1
        Next
    End With
    de.cn.CommitTrans
    varTrans = False
    
    MsgBox "Programación generada correctamente." & vbCr & vbCr & "Año  :  " & txtAño & vbCr & "Semana  :  " & txtSemana & vbCr & "Programa  :  " & varPrograma & vbCr & "Inicio de producción  :  " & dtpFProduccion.Value, vbInformation, "Mensaje"
    
    lblTotParesDisp = "0"
    lblTotParesSel = "0"
    
    LlenaDisponibles
    LlenaSeleccionados
    SumaParesSel
    SumaParesDisp
    
    Exit Sub
    
error:
    If varTrans Then de.cn.RollbackTrans
    MsgBox Err.Description, vbCritical, "Error"
End Sub
  

Private Sub btnEnviaAProgamacion_Click()

End Sub

Private Sub btnEnviaAPrograma_Click()

End Sub

Private Sub btnImprimirPreProgramacion_Click()
    On Error GoTo error
    
    With arPreProgramacion
        .adoDatos.ConnectionString = de.cn.ConnectionString
        .adoDatos.Source = "select ep.pedido, dp.LoteTemp, dp.TotPrsRen as pares , e.Estilo, c.cveCorrida,c.Corrida, cb.cvecombinacion, cb.Combinacion, cl.cvecliente, cl.cliente," & _
        "dp.p10, dp.p105, dp.p11, dp.p115, dp.p12, dp.p125, dp.p13, dp.p135, dp.p14, dp.p145, dp.p15, " & _
        "dp.p155, dp.p16, dp.p165, dp.p17, dp.p175, dp.p18, dp.p185, dp.p19, dp.p195, dp.p20, dp.p205, dp.p21, " & _
        "dp.p215, dp.p22, dp.p225, dp.p23, dp.p235, dp.p24, dp.p245, dp.p25, dp.p255, dp.p26, dp.p265, dp.p27,  " & _
        "dp.p275 , dp.p28, dp.p285, dp.p29, dp.p295, dp.p30, dp.p305, dp.p31, dp.p315 " & _
        "from DetPedidos dp " & _
        "inner join encpedidos ep on dp.Pedido = ep.Pedido " & _
        "inner join Productos p on dp.Producto = p.cveProducto " & _
        "left join estilos e on p.Estilo = e.cveEstilo " & _
        "left join Corridas c on p.Corrida = c.cveCorrida " & _
        "left join Combinaciones cb on p.Combinacion = cb.cveCombinacion " & _
        "left join Clientes  cl on ep.Cliente = cl.cveCliente " & _
        "Where dp.lotificado = 'NO' And dp.lotetemp > 0 " & _
        "Order by  dp.lotetemp"

        .PageSettings.PaperSize = 1
        .PageSettings.Orientation = ddOLandscape
        .PageSettings.LeftMargin = 300
        .PageSettings.RightMargin = 0
        .PageSettings.TopMargin = 900
        .PageSettings.BottomMargin = 200

        .lblFecImpreso = Date + Time

        .Show
    End With
    Exit Sub
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnEnviaAPreLotificación_Click()

End Sub

Private Sub btnMostrar_Click()
    On Error GoTo error
    
    If dtpFEntDel.Value > dtpFEntAl.Value Then MsgBox "La fecha de inicial debe ser menor o igual a la fecha final", vbCritical, "Mensaje": Exit Sub

    LlenaDisponibles
    LlenaSeleccionados
    
    SumaParesDisp
    SumaParesSel
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnSalir_Click()
    Unload Me
End Sub

Private Sub btnSeleccionar_Click()
    On Error GoTo error
    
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
        rsLote.Open "select isnull(MAX(LoteTemp),0) + 1 as varLoteTemp from DetPedidos ", de.cn, adOpenKeyset, adLockReadOnly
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
            If rsProducto.RecordCount <= 0 Then MsgBox "Error al localizar el producto del pedido", vbCritical, "Mensaje": de.cn.RollbackTrans: Exit Sub
            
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

            de.cn.Execute "update detpedidos set lotetemp = " & varLoteTemp & ", Prelotificado = 'SI' where pedido = " & varPedido & " and renglon = " & varRen
            varLoteTemp = varLoteTemp + 1
        Next
        
        de.cn.CommitTrans
        varTrans = False
        
        LlenaDisponibles
        LlenaSeleccionados
        SumaParesDisp
        SumaParesSel
    End With
    Exit Sub
    
error:
    If varTrans Then de.cn.RollbackTrans
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub dtpFProduccion_Change()
    CalculaSemanayAño
End Sub

Private Sub dtpFProduccion_Click()
    CalculaSemanayAño
End Sub

Private Sub Form_Load()
    dtpFEntDel.Value = Date - 14
    dtpFEntAl.Value = Date + 30
    
    dtpFProduccion.Value = Date
    CalculaSemanayAño
    
End Sub

Private Sub Form_Resize()
    sprDisp.Width = Me.Width - 800
    sprSel.Width = Me.Width - 800
End Sub

Private Sub sprDisp_Click(ByVal Col As Long, ByVal Row As Long)
    On Error GoTo error
    
    
    If Col = 14 Then
        Dim varTrans As Boolean
        
        With sprDisp
            .Col = 14
            .Row = Row
            If .TypeButtonText = "Agregar" Then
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
                
                'Dim varLoteTemp As Double
                Dim varPedido As Double
                Dim varPrograma As Double
                Dim varRen As Integer
                Dim varEstilo As String
                Dim varCor As Integer
                Dim varComb As Integer
                Dim varRenglon As String
                
                
                de.cn.BeginTrans
                varTrans = True
                    
                rsLote.Open "select isnull(MAX(LoteTemp),0) + 1 as varLoteTemp from DetPedidos ", de.cn, adOpenKeyset, adLockReadOnly
                
                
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
                

            
                de.cn.Execute "update detpedidos set lotetemp = " & rsLote!varLoteTemp & ", Prelotificado = 'SI'   where pedido = " & varPedido & " and renglon = " & varRen
                de.cn.CommitTrans
                varTrans = False
             
                varRenglon = .Row
                
                LlenaDisponibles
                LlenaSeleccionados
                
                If varRenglon > .MaxRows Then varRenglon = varRenglon - 1
                .SetActiveCell .MaxCols - 1, varRenglon
                
                SumaParesDisp
                SumaParesSel
               
                '.Col = 11
                '.TypeButtonText = "Agregado"
                '.ForeColor = vbRed
            End If
        End With
        btnMostrar.SetFocus
    
    End If
    Exit Sub
    
error:
    If varTrans Then de.cn.RollbackTrans
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub sprSel_Click(ByVal Col As Long, ByVal Row As Long)
    On Error GoTo error
    Dim varTrans As Boolean
    Dim varRenglon
    
    varTrans = False
    
    If Col = 15 Then
        Dim varLoteTemp As Double
        
        With sprSel
            .Row = Row
            .Col = 1: varLoteTemp = Val(.Text)
            
            If MsgBox("Desea quitar de la selección el lote  :  " & varLoteTemp, vbQuestion + vbYesNo + vbDefaultButton2, "¡¡  C O N F I R M A C I Ó N  !!") = vbNo Then Exit Sub
            de.cn.BeginTrans
            varTrans = True
            
            'de.cn.Execute "delete programash where lotetemp = " & varLoteTemp
            ''checar si se va a insertar en lotes
            de.cn.Execute "update detpedidos set lotetemp = 0, Prelotificado = 'NO' where lotetemp = " & varLoteTemp
            de.cn.CommitTrans
            varTrans = False
            
            varRenglon = .Row
            
            LlenaDisponibles
            LlenaSeleccionados
            
            If varRenglon > .MaxRows Then varRenglon = varRenglon - 1
            .SetActiveCell .MaxCols - 1, varRenglon
            
            SumaParesDisp
            SumaParesSel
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
