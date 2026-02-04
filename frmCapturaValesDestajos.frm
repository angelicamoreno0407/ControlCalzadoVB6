VERSION 5.00
Object = "{F856EC8B-F03C-4515-BDC6-64CBD617566A}#8.0#0"; "fpSPR80.OCX"
Begin VB.Form frmCapturaValesDestajos 
   BackColor       =   &H00BF6624&
   Caption         =   "Captura de vales de destajo"
   ClientHeight    =   9075
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   15675
   LinkTopic       =   "Form1"
   ScaleHeight     =   9075
   ScaleWidth      =   15675
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      BackColor       =   &H00BF6624&
      Caption         =   "Ordenar"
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
      Height          =   615
      Left            =   450
      TabIndex        =   8
      Top             =   300
      Width           =   3765
      Begin VB.OptionButton optPorLote 
         BackColor       =   &H00BF6624&
         Caption         =   "Por lote"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   1875
         TabIndex        =   10
         Top             =   225
         Width           =   1065
      End
      Begin VB.OptionButton optPorAplicacion 
         BackColor       =   &H00BF6624&
         Caption         =   "Por aplicación"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   225
         TabIndex        =   9
         Top             =   225
         Value           =   -1  'True
         Width           =   1440
      End
   End
   Begin VB.TextBox txtCodigo 
      Alignment       =   2  'Center
      Height          =   285
      Left            =   1350
      TabIndex        =   5
      Top             =   1425
      Width           =   2340
   End
   Begin VB.TextBox txtEmpleado 
      Alignment       =   2  'Center
      Height          =   285
      Left            =   1500
      TabIndex        =   2
      Top             =   1050
      Width           =   915
   End
   Begin FPSpreadADO.fpSpread sprDet 
      Height          =   6840
      Left            =   450
      TabIndex        =   0
      Top             =   1800
      Width           =   14715
      _Version        =   524288
      _ExtentX        =   25956
      _ExtentY        =   12065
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
      MaxCols         =   11
      MaxRows         =   1
      SpreadDesigner  =   "frmCapturaValesDestajos.frx":0000
   End
   Begin VB.Label Label4 
      BackStyle       =   0  'Transparent
      Caption         =   "Dpto.:"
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
      Height          =   280
      Left            =   7425
      TabIndex        =   12
      Top             =   1070
      Width           =   615
   End
   Begin VB.Label lblDepartamento 
      BackStyle       =   0  'Transparent
      ForeColor       =   &H00FFFFFF&
      Height          =   280
      Left            =   8100
      TabIndex        =   11
      Top             =   1070
      Width           =   4140
   End
   Begin VB.Label lblSuma 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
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
      Height          =   315
      Left            =   11250
      TabIndex        =   7
      Top             =   1425
      Width           =   2265
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Suma (semana actual):"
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
      Height          =   315
      Left            =   7650
      TabIndex        =   6
      Top             =   1425
      Width           =   3315
   End
   Begin VB.Label Label5 
      BackStyle       =   0  'Transparent
      Caption         =   "Código:"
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
      Height          =   260
      Left            =   450
      TabIndex        =   4
      Top             =   1500
      Width           =   840
   End
   Begin VB.Label lblEmpleado 
      BackStyle       =   0  'Transparent
      ForeColor       =   &H00FFFFFF&
      Height          =   280
      Left            =   2550
      TabIndex        =   3
      Top             =   1070
      Width           =   4815
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "Empleado:"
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
      Height          =   260
      Left            =   450
      TabIndex        =   1
      Top             =   1125
      Width           =   915
   End
End
Attribute VB_Name = "frmCapturaValesDestajos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub SumaTotales()
    Dim r As Double
    Dim varTotal As Double
    
    With sprDet
        If .MaxRows > 0 Then
            .Col = 9
            For r = 1 To .MaxRows
                .Row = r: varTotal = varTotal + Val(Format(.Text, "#0.00"))
            Next
        End If
        
        lblSuma = Format(varTotal, "#,##0.00")
    End With
End Sub

Private Sub MuestraDatos()
    If Trim(txtEmpleado) = "" Then Exit Sub
    
    Dim varOrden As String
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    sprDet.MaxRows = 0
    
    If optPorAplicacion Then varOrden = " Order by v.fechaalta " Else varOrden = " order by v.lote, e.estilo, c.corrida, co.combinacion "
    
    rs.Open "select distinct v.lote, e.estilo, c.corrida, co.combinacion, f.cvefraccion, f.fraccion, v.pu, v.Pares,v.Importe, v.fechaalta " & _
        "from ValesDestajosPagados v " & _
        "inner join lotes l on v.Lote = l.Lote " & _
        "inner join detpedidos d on l.Pedido = d.Pedido and l.renpedido = d.renglon " & _
        "inner join productos p on d.producto = p.cveproducto " & _
        "inner join estilos e on p.Estilo = e.cveEstilo " & _
        "inner join Corridas c on p.Corrida = c.cveCorrida " & _
        "inner join Combinaciones co on p.Combinacion = co.cveCombinacion " & _
        "inner join fracciones f on v.fraccion = f.cvefraccion " & _
        "Where v.año = 0 And v.semana = 0 And v.empleado = " & Val(txtEmpleado) & varOrden, de.cn, adOpenKeyset, adLockReadOnly
    
    If rs.RecordCount > 0 Then
        With sprDet
            Do While Not rs.EOF
                .MaxRows = .MaxRows + 1
                .Row = .MaxRows
                
                .Col = 1: .Text = rs!LOTE
                .Col = 2: .Text = rs!Estilo
                .Col = 3: .Text = rs!Corrida
                .Col = 4: .Text = rs!Combinacion
                .Col = 5: .Text = rs!cveFraccion
                .Col = 6: .Text = rs!fraccion
                .Col = 7: .Text = Format(rs!PU, "#,##0.00")
                .Col = 8: .Text = Format(rs!Pares, "#,##0")
                .Col = 9: .Text = Format(rs!Importe, "#,##0.00")
                .Col = 10: .Text = rs!fechaalta
                
                rs.MoveNext
            Loop
            
            .SetActiveCell .MaxCols - 1, .MaxRows
        End With
    End If
    
    SumaTotales
End Sub

Private Sub Form_Resize()
    On Error Resume Next
    
    sprDet.Width = Me.Width - 1000
    sprDet.Height = Me.Height - 2900
End Sub

Private Sub optPorAplicacion_Click()
    On Error GoTo error
    MuestraDatos
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub optPorLote_Click()
    On Error GoTo error
    MuestraDatos
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub sprDet_ButtonClicked(ByVal Col As Long, ByVal Row As Long, ByVal ButtonDown As Integer)
  On Error GoTo error
    With sprDet
        .Row = Row
        If Col = .MaxCols Then
            Dim varLote As Double
            Dim varFraccion As Integer
            
            Dim rs As ADODB.Recordset
            Set rs = New ADODB.Recordset
            
            .Col = 1: varLote = Val(.Text)
            .Col = 5: varFraccion = Val(.Text)
            
            rs.Open "select * from valesdestajospagados where lote = " & varLote & " and fraccion = " & varFraccion, de.cn, adOpenKeyset, adLockReadOnly
            If rs.RecordCount > 0 Then
                If rs!semana > 0 Then
                    MsgBox "Nomina ya cerrada. No se permite modificar la lectura de vales.", vbCritical, "Mensaje"
                    Exit Sub
                End If
            End If
            
            de.cn.Execute "delete valesdestajospagados where lote = " & varLote & " and fraccion = " & varFraccion
            MuestraDatos
            txtCodigo.SetFocus
        End If
    End With
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtCodigo_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    
    If Trim(txtCodigo) = "" Then Exit Sub
    
    If KeyAscii = 13 Then
        Dim varFraccion As Double
        Dim varLote As Double
        
        varFraccion = Left(Format(txtCodigo, "0000000000#"), 4)
        varLote = Right(Format(txtCodigo, "0000000000#"), 7)
        
        Dim rs As ADODB.Recordset
        Dim rsEmp As ADODB.Recordset
        
        Set rs = New ADODB.Recordset
        Set rsEmp = New ADODB.Recordset
        
        ' valido si ya está pagado
        rs.Open "select * from valesdestajospagados where lote = " & varLote & " and fraccion = " & varFraccion, de.cn, adOpenKeyset, adLockReadOnly
        If rs.RecordCount > 0 Then
            If rs!semana > 0 Then
                MsgBox "Vale ya PAGADO al empleado :  " & rs!empleado & ", año  :  " & rs!año & ",  semana  :  " & rs!semana
                txtCodigo = ""
                Exit Sub
            Else
                MsgBox "Vale ya APLICADO al empleado :  " & rs!empleado & "   en la nómina actual.", vbCritical, "Mensaje"
                txtCodigo = ""
                Exit Sub
            End If
        End If
        rs.Close
        
        rs.Open "select l.lote, f.cvefraccion, m.Costo, sum(l.totprsprogramados) as Pares, m.Costo * sum(l.totprsprogramados) as Importe " & _
            "from lotes l " & _
            "inner join detpedidos d on l.pedido = d.pedido and l.renpedido = d.renglon " & _
            "inner join productos p on d.producto = p.cveproducto " & _
            "inner join mobra m on d.producto = m.producto " & _
            "inner join fracciones f on m.fraccion = f.cvefraccion " & _
            "where lote = " & varLote & " and m.fraccion = " & varFraccion & _
            " group by l.lote, f.cvefraccion, m.Costo", de.cn, adOpenKeyset, adLockReadOnly
        
        If rs.RecordCount > 0 Then
            rsEmp.Open "select * from empleados where cveempleado = " & Val(txtEmpleado), de.cn, adOpenKeyset, adLockReadOnly
            If rs.RecordCount <= 0 Then MsgBox "Error al identificar el departamento al que pertenece el empleado.", vbCritical, "Mensaje": de.cn.RollbackTrans: txtCodigo = "": txtCodigo.SetFocus: Exit Sub
            
            de.cn.Execute "insert valesdestajospagados values(" & rs!LOTE & ", " & rs!cveFraccion & ", " & rsEmp!departamento & ", " & Val(txtEmpleado) & ", " & rs!Costo & ", " & rs!Pares & ", " & rs!Costo * rs!Pares & ", 0, 0, " & varUsuario & ", '" & FechaYHoraServidor & "', 0, '20010101')"

            MuestraDatos
            txtCodigo = ""
            txtCodigo.SetFocus
        Else
            MsgBox "No existe información con los datos indicados"
            txtCodigo = ""
        End If
        
        Exit Sub
    End If
    
    ValidaSoloEntero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtEmpleado_Change()
    lblEmpleado = ""
    sprDet.MaxRows = 0
End Sub

Private Sub txtEmpleado_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    
    If KeyAscii = 13 Then
        If Trim(txtEmpleado) = "" Then
            varAyudaCatalogo = "Empleados"
            frmAyudaCatalogos.Show 1
            txtEmpleado = varcveAyuda
        End If
        
        txtempleado_Validate True
        If Trim(txtEmpleado) <> "" Then txtCodigo.SetFocus
        Exit Sub
    End If
    
    ValidaSoloEntero KeyAscii
    
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtempleado_Validate(Cancel As Boolean)
    On Error GoTo error
    If Trim(txtEmpleado) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select cveempleado, empleado, d.departamento " & _
        "from empleados e " & _
        "inner join deptosNom d on e.departamento = d.cvedepartamento " & _
        "where cveempleado = " & Val(txtEmpleado), de.cn, adOpenKeyset, adLockReadOnly
        
    If rs.RecordCount > 0 Then
        txtEmpleado = rs!cveempleado
        lblEmpleado = rs!empleado
        lblDepartamento = rs!departamento
        
        MuestraDatos
    Else
        MsgBox "No existe empleado con la clave indicada", vbCritical, "Mensaje"
        txtEmpleado = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

