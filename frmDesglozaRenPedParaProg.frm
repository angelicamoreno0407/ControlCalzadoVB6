VERSION 5.00
Object = "{F856EC8B-F03C-4515-BDC6-64CBD617566A}#8.0#0"; "fpSPR80.OCX"
Begin VB.Form frmDesglozaRenPedParaProg 
   BackColor       =   &H00BF6624&
   Caption         =   "Desgloce de renglón"
   ClientHeight    =   8490
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   15750
   LinkTopic       =   "Form1"
   ScaleHeight     =   8490
   ScaleWidth      =   15750
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton btnEnviarRestante 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Enviar restante"
      Height          =   420
      Left            =   375
      Style           =   1  'Graphical
      TabIndex        =   23
      Top             =   3000
      Width           =   1065
   End
   Begin VB.CommandButton btnSalir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Salir"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   5250
      Picture         =   "frmDesglozaRenPedParaProg.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   22
      Top             =   7275
      Width           =   735
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00BF6624&
      Height          =   690
      Left            =   375
      TabIndex        =   11
      Top             =   75
      Width           =   14790
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "Pedido:"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   150
         TabIndex        =   21
         Top             =   300
         Width           =   540
      End
      Begin VB.Label Label2 
         BackStyle       =   0  'Transparent
         Caption         =   "Renglón:"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   2025
         TabIndex        =   20
         Top             =   300
         Width           =   765
      End
      Begin VB.Label lblRenglon 
         Alignment       =   2  'Center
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
         Height          =   240
         Left            =   2700
         TabIndex        =   19
         Top             =   300
         Width           =   615
      End
      Begin VB.Label Label4 
         BackStyle       =   0  'Transparent
         Caption         =   "Producto:"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   3375
         TabIndex        =   18
         Top             =   300
         Width           =   765
      End
      Begin VB.Label lblProduto 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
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
         Height          =   240
         Left            =   4200
         TabIndex        =   17
         Top             =   300
         Width           =   990
      End
      Begin VB.Label Label6 
         BackStyle       =   0  'Transparent
         Caption         =   "Estilo:"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   5250
         TabIndex        =   16
         Top             =   300
         Width           =   540
      End
      Begin VB.Label lblEstilo 
         BackStyle       =   0  'Transparent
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
         Height          =   240
         Left            =   5850
         TabIndex        =   15
         Top             =   300
         Width           =   2415
      End
      Begin VB.Label Label8 
         BackStyle       =   0  'Transparent
         Caption         =   "Combinación:"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   8475
         TabIndex        =   14
         Top             =   300
         Width           =   990
      End
      Begin VB.Label lblPedido 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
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
         Height          =   240
         Left            =   750
         TabIndex        =   13
         Top             =   300
         Width           =   1215
      End
      Begin VB.Label lblCombinacion 
         BackStyle       =   0  'Transparent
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
         Height          =   240
         Left            =   9600
         TabIndex        =   12
         Top             =   300
         Width           =   3765
      End
   End
   Begin VB.CommandButton btnGuardar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Guardar"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   4050
      Picture         =   "frmDesglozaRenPedParaProg.frx":051B
      Style           =   1  'Graphical
      TabIndex        =   10
      Top             =   7275
      Width           =   760
   End
   Begin VB.CommandButton btnQuitaRen 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Quitar renglón"
      Height          =   420
      Left            =   2400
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   3000
      Width           =   1065
   End
   Begin VB.CommandButton btnAgregaRen 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Agregar renglón"
      Height          =   420
      Left            =   3525
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   3000
      Width           =   1065
   End
   Begin VB.CommandButton btnProcesar 
      Caption         =   "Procesar"
      Height          =   390
      Left            =   14025
      TabIndex        =   2
      Top             =   3000
      Visible         =   0   'False
      Width           =   1065
   End
   Begin VB.TextBox txtFactor 
      Alignment       =   2  'Center
      Height          =   315
      Left            =   12750
      TabIndex        =   1
      Top             =   3000
      Visible         =   0   'False
      Width           =   990
   End
   Begin FPSpreadADO.fpSpread sprDesgloce 
      Height          =   3690
      Left            =   300
      TabIndex        =   3
      Top             =   3525
      Width           =   14790
      _Version        =   524288
      _ExtentX        =   26088
      _ExtentY        =   6509
      _StockProps     =   64
      EditEnterAction =   5
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      MaxCols         =   45
      MaxRows         =   1
      SpreadDesigner  =   "frmDesglozaRenPedParaProg.frx":0B06
   End
   Begin FPSpreadADO.fpSpread sprOrigen 
      Height          =   1890
      Left            =   375
      TabIndex        =   24
      Top             =   900
      Width           =   14790
      _Version        =   524288
      _ExtentX        =   26088
      _ExtentY        =   3334
      _StockProps     =   64
      EditEnterAction =   5
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      MaxCols         =   45
      MaxRows         =   2
      SpreadDesigner  =   "frmDesglozaRenPedParaProg.frx":1BDD
   End
   Begin VB.Label Label10 
      BackStyle       =   0  'Transparent
      Caption         =   "Total desglozado:"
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
      Left            =   375
      TabIndex        =   9
      Top             =   7650
      Width           =   1905
   End
   Begin VB.Label lblTotalDesglozado 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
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
      Left            =   2400
      TabIndex        =   8
      Top             =   7650
      Width           =   1500
   End
   Begin VB.Label Label7 
      BackStyle       =   0  'Transparent
      Caption         =   "Total a desglozar:"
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
      Left            =   375
      TabIndex        =   7
      Top             =   7350
      Width           =   1980
   End
   Begin VB.Label lblTotalOrigen 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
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
      Left            =   2400
      TabIndex        =   6
      Top             =   7350
      Width           =   1500
   End
   Begin VB.Label Label5 
      BackStyle       =   0  'Transparent
      Caption         =   "Factor divisor:"
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   11700
      TabIndex        =   0
      Top             =   3075
      Visible         =   0   'False
      Width           =   1065
   End
End
Attribute VB_Name = "frmDesglozaRenPedParaProg"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim varRenSel As Integer

Private Sub CalculaResto()
    Dim varParesEnviados As Double
    Dim varResto As Double
    
    Dim r As Integer
    Dim c As Integer
    
    With sprDesgloce
        If .MaxRows > 0 Then
            For c = 1 To .MaxCols
                .Col = c
                varParesEnviados = 0
                varResto = 0
                For r = 1 To .MaxRows
                    .Row = r
                    varParesEnviados = varParesEnviados + Val(Format(.Text, "#0"))
                Next
                
                sprOrigen.Col = c
                sprOrigen.Row = 1
                varResto = Val(Format(sprOrigen.Text, "#0")) - varParesEnviados
                sprOrigen.Row = 2
                'If varResto < 0 Then MsgBox "Se ha generado un sobrante negativo, verifíque el desgloce.", vbCritical, "Mensaje"
                If varResto <> 0 Then sprOrigen.Text = varResto: If varResto < 0 Then sprOrigen.ForeColor = vbRed Else sprOrigen.ForeColor = vbBlack Else sprOrigen.Text = ""
            Next
        End If
    End With
    
    'SumaTotalRen
End Sub

Private Sub SumaGeneral()
    Dim r As Integer
    Dim varTotal As Double
    
    With sprDesgloce
        If .MaxRows > 0 Then
            .Col = .MaxCols
            
            For r = 1 To .MaxRows
                .Row = r
                varTotal = varTotal + Val(Format(.Text, "#0"))
            Next
            lblTotalDesglozado = Format(varTotal, "#,##0")
        End If
    End With
    
End Sub

Private Function EquivalenciaPuntos(varCol As Integer)
    If varCol = 1 Then EquivalenciaPuntos = 10
    If varCol = 2 Then EquivalenciaPuntos = 10.5
    If varCol = 3 Then EquivalenciaPuntos = 11
    If varCol = 4 Then EquivalenciaPuntos = 11.5
    If varCol = 5 Then EquivalenciaPuntos = 12
    If varCol = 6 Then EquivalenciaPuntos = 12.5
    If varCol = 7 Then EquivalenciaPuntos = 13
    If varCol = 8 Then EquivalenciaPuntos = 13.5
    If varCol = 9 Then EquivalenciaPuntos = 14
    If varCol = 10 Then EquivalenciaPuntos = 14.5
    If varCol = 11 Then EquivalenciaPuntos = 15
    If varCol = 12 Then EquivalenciaPuntos = 15.5
    If varCol = 13 Then EquivalenciaPuntos = 16
    If varCol = 14 Then EquivalenciaPuntos = 16.5
    If varCol = 15 Then EquivalenciaPuntos = 17
    If varCol = 16 Then EquivalenciaPuntos = 17.5
    If varCol = 17 Then EquivalenciaPuntos = 18
    If varCol = 18 Then EquivalenciaPuntos = 18.5
    If varCol = 19 Then EquivalenciaPuntos = 19
    If varCol = 20 Then EquivalenciaPuntos = 19.5
    If varCol = 21 Then EquivalenciaPuntos = 20
    If varCol = 22 Then EquivalenciaPuntos = 20.5
    If varCol = 23 Then EquivalenciaPuntos = 21
    If varCol = 24 Then EquivalenciaPuntos = 21.5
    If varCol = 25 Then EquivalenciaPuntos = 22
    If varCol = 26 Then EquivalenciaPuntos = 22.5
    If varCol = 27 Then EquivalenciaPuntos = 23
    If varCol = 28 Then EquivalenciaPuntos = 23.5
    If varCol = 29 Then EquivalenciaPuntos = 24
    If varCol = 30 Then EquivalenciaPuntos = 24.5
    If varCol = 31 Then EquivalenciaPuntos = 25
    If varCol = 32 Then EquivalenciaPuntos = 25.5
    If varCol = 33 Then EquivalenciaPuntos = 26
    If varCol = 34 Then EquivalenciaPuntos = 26.5
    If varCol = 35 Then EquivalenciaPuntos = 27
    If varCol = 36 Then EquivalenciaPuntos = 27.5
    If varCol = 37 Then EquivalenciaPuntos = 28
    If varCol = 38 Then EquivalenciaPuntos = 28.5
    If varCol = 39 Then EquivalenciaPuntos = 29
    If varCol = 40 Then EquivalenciaPuntos = 29.5
    If varCol = 41 Then EquivalenciaPuntos = 30
    If varCol = 42 Then EquivalenciaPuntos = 30.5
    If varCol = 43 Then EquivalenciaPuntos = 31
    If varCol = 44 Then EquivalenciaPuntos = 31.5
End Function

Private Function ValidaPrsPorPunto()
    Dim r As Integer
    Dim c As Integer
    Dim varTotCol As Double
    
    varTotCol = 0
    
    With sprDesgloce
        If .MaxRows > 0 Then
            For c = 1 To .MaxCols - 1
                .Col = c
                For r = 1 To .MaxRows
                    .Row = r
                    varTotCol = varTotCol + Val(Format(.Text, "#0"))
                Next
                
                sprOrigen.Row = 1
                sprOrigen.Col = c
                
                ' comparo la suma del desgloce del punto con el total de pares por punto que se deben desglozar
                If Val(Format(sprOrigen.Text, "#0")) <> varTotCol Then
                    MsgBox "No coinciden los pares desglozados del punto  :  " & EquivalenciaPuntos(c) & "  con la cantidad original.", vbCritical, "Mensaje"
                    ValidaPrsPorPunto = False
                End If
            Next
        End If
    End With
End Function

Private Sub SumaTotalRen()
    Dim varTotCol As Double
    Dim varTotRen As Double
    Dim r As Integer
    Dim c As Integer
    
    varTotRen = 0
    
    With sprDesgloce
        If .MaxRows > 0 Then
            For r = 1 To .MaxRows
                .Row = r
                varTotRen = 0
                For c = 1 To .MaxCols - 1
                    .Col = c: varTotRen = varTotRen + Val(Format(.Text, "#0"))
                Next
                .Col = .MaxCols: .Text = Format(varTotRen, "#,##0")
            Next
        End If
    End With
    
    CalculaResto
    SumaGeneral
End Sub

Private Sub OcultaColumnas()
    Dim c As Integer
    With sprOrigen
        For c = 1 To .MaxCols - 1
            .Col = c
            If Val(Format(.Text, "#0")) = 0 Then .ColWidth(c) = 0: sprDesgloce.ColWidth(c) = 0
        Next
    End With
End Sub

Private Sub btnAgregaRen_Click()
    sprDesgloce.MaxRows = sprDesgloce.MaxRows + 1
End Sub


Private Sub btnEnviarRestante_Click()
    On Error GoTo error
    CalculaResto
    Dim c As Integer
    
    ' valido que no existan negativos en el resto
    With sprOrigen
        .Row = 2
        For c = 1 To .MaxCols
            .Col = c
            
            If Val(Format(.Text, "#0")) < 0 Then MsgBox "Existen cantidades negativas en el resto, verifíque las cantidades distribuidas previamente. Proceso cancelado.", vbCritical, "Mensaje": Exit Sub
        Next
    End With
    
    With sprDesgloce
        .Row = .MaxRows
        .Col = .MaxCols
        
        If Val(Format(.Text, "#0")) > 0 Then MsgBox "El último renglón ya contiene cantidades, debe dejarlo vacío para poder enviar el resto o agregue un renglón para enviar a este el resto.", vbCritical, "Mensaje": Exit Sub
        
        sprOrigen.Row = 2
        For c = 1 To sprOrigen.MaxCols
            sprOrigen.Col = c
            
            .Row = .MaxRows
            .Col = c
            If Val(sprOrigen.Text) <> 0 Then .Text = Val(sprOrigen.Text) Else .Text = ""
        Next
    End With
    
    SumaTotalRen
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnGuardar_Click()
    On Error GoTo error
    
    Dim r As Integer
    Dim c As Integer
    
    Dim rs As ADODB.Recordset
    Dim varTrans As Boolean
    Dim varCant(45) As Integer
    Dim varLoteTemp As Double
    Dim varParesDesglozados As Double
    
    varTrans = False
    
    Set rs = New ADODB.Recordset
    
    SumaTotalRen
    
    
    With sprDesgloce
        If .MaxRows > 0 Then
            For r = 1 To .MaxRows
                .Row = r
                .Col = .MaxCols
                If Val(Format(.Text, "#0")) <= 0 Then MsgBox "El renglón  " & r & "   no cuenta con pares para procesar. Proceso cancelado.", vbCritical, "Mensaje": Exit Sub
            Next
        Else
            MsgBox "No existen renglones para procesar.", vbCritical, "Mensaje": Exit Sub
        End If
    End With
    
    ' valido que el total de pares por punto sea desglozado correctamente
    With sprDesgloce
        For c = 1 To .MaxCols
            .Col = c
            varParesDesglozados = 0
            
            For r = 1 To .MaxRows
                .Row = r
                varParesDesglozados = varParesDesglozados + Val(Format(.Text, "#0"))
            Next
            
            sprOrigen.Col = c
            sprOrigen.Row = 1
            
            If Val(Format(sprOrigen.Text, "#0")) <> varParesDesglozados Then MsgBox "Existe una inconsistencia de pares en el punto " & EquivalenciaPuntos(c) & ", verifíque su desgloce. Proceso cancelado.", vbCritical, "Mensaje": Exit Sub
        Next
    End With
    
    If Val(Format(lblTotalOrigen, "#0")) <> Val(Format(lblTotalDesglozado, "#0")) Then MsgBox "No coinciden los pares a desglozar con los pares desglozados. Proceso cancelado.", vbCritical, "Mensaje": Exit Sub
    
    de.cn.BeginTrans
    varTrans = True
    
    ' valido el estatus del pedido
    rs.Open "select * from encpedidos where pedido = " & Val(lblPedido), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        If rs!Estatus <> "A" Then MsgBox "Pedido con estatus diferente a ACTIVO, no se permite su lotificación. Proceso cancelado.", vbCritical, "Mensaje": de.cn.RollbackTrans: Exit Sub
    Else
        MsgBox "Error al localizar el pedido. Proceso cancelado.", vbCritical, "Mensaje"
        de.cn.RollbackTrans
        Exit Sub
    End If
    rs.Close
    
    rs.Open "Select * from detpedidos where pedido = " & Val(lblPedido) & " and renglon = " & Val(lblREnglon), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        If rs!Estatus <> "A" Then MsgBox "Renglón con estatus diferente a activo. Verifique la información.", vbCritical, "Mensaje": de.cn.RollbackTrans: Exit Sub
        If rs!lotificado = "SI" Then MsgBox "Lote previamente lotificado. Ya no se permite su selección para lotificar.", vbCritical, "Mensaje": de.cn.RollbackTrans: Exit Sub
        If rs!prelotificado = "SI" Then MsgBox "Lote previamente prelotificado. Ya no se permite su selección.", vbCritical, "Mensaje": de.cn.RollbackTrans: Exit Sub
        
    Else
        MsgBox "No se localiza el renglón  " & Val(lblREnglon) & "  del pedido  " & Val(lblPedido) & ". Proceso cancelado.", vbCritical, "Mensaje"
        de.cn.RollbackTrans
        Exit Sub
    End If
    rs.Close
    
    ' recupero el lote temporal siguiente
    
    rs.Open "select isnull(max(lotetemp), 0) + 1 as LoteTemp from prelotificado", de.cn, adOpenKeyset, adLockReadOnly
    varLoteTemp = rs!lotetemp
    
    With sprDesgloce
        For r = 1 To .MaxRows
            .Row = r
            For c = 1 To .MaxCols
                .Col = c
                varCant(c) = Val(Format(.Text, "##0"))
            Next
            de.cn.Execute "insert prelotificado values(" & varLoteTemp & ", " & Val(lblPedido) & ", " & Val(lblREnglon) & ", " & varCant(1) & ", " & varCant(2) & ", " & varCant(3) & ", " & varCant(4) & ", " & varCant(5) & ", " & varCant(6) & ", " & varCant(7) & ", " & varCant(8) & ", " & varCant(9) & _
            ", " & varCant(10) & ", " & varCant(11) & ", " & varCant(12) & ", " & varCant(13) & ", " & varCant(14) & ", " & varCant(15) & ", " & varCant(16) & ", " & varCant(17) & ", " & varCant(18) & ", " & varCant(19) & _
            ", " & varCant(20) & ", " & varCant(21) & ", " & varCant(22) & ", " & varCant(23) & ", " & varCant(24) & ", " & varCant(25) & ", " & varCant(26) & ", " & varCant(27) & ", " & varCant(28) & ", " & varCant(29) & _
            ", " & varCant(30) & ", " & varCant(31) & ", " & varCant(32) & ", " & varCant(33) & ", " & varCant(34) & ", " & varCant(35) & ", " & varCant(36) & ", " & varCant(37) & ", " & varCant(38) & ", " & varCant(39) & _
            ", " & varCant(40) & ", " & varCant(41) & ", " & varCant(42) & ", " & varCant(43) & ", " & varCant(44) & ", " & varCant(45) & ", 'NO')"
            
            varLoteTemp = varLoteTemp + 1
        Next
    End With
    
    de.cn.Execute "update detpedidos set prelotificado = 'SI' where pedido = " & Val(lblPedido) & " and renglon = " & Val(lblREnglon)
    
    de.cn.CommitTrans
    varTrans = False
    
    Unload Me
    Exit Sub
    
error:
    If varTrans Then de.cn.RollbackTrans
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnQuitaRen_Click()
    On Error GoTo error
    If varRenSel > 0 Then If MsgBox("Confirme que desea quitar el renglón  : " & varRenSel & " ?", vbYesNo + vbDefaultButton2 + vbQuestion, "¡¡  CONFIRMACIÓN  !!") = vbNo Then Exit Sub
    
    sprDesgloce.DeleteRows varRenSel, 1
    sprDesgloce.MaxRows = sprDesgloce.MaxRows - 1
    
    SumaTotalRen
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnSalir_Click()
    Unload Me
End Sub

Private Sub Form_Activate()
    OcultaColumnas
End Sub

Private Sub Form_Resize()
    sprOrigen.Width = Me.Width - 600
    sprDesgloce.Width = Me.Width - 600
End Sub

Private Sub sprDesgloce_Change(ByVal Col As Long, ByVal Row As Long)
    On Error GoTo error
    SumaTotalRen
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub sprDesgloce_Click(ByVal Col As Long, ByVal Row As Long)
    On Error GoTo error
    varRenSel = Row
    SumaTotalRen
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub sprDesgloce_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    SumaTotalRen
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub sprDesgloce_LostFocus()
    On Error GoTo error
    SumaTotalRen
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub sprOrigen_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub
