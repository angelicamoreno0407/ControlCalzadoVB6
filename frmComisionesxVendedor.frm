VERSION 5.00
Object = "{F856EC8B-F03C-4515-BDC6-64CBD617566A}#8.0#0"; "fpSPR80.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmComisionesxVendedor 
   BackColor       =   &H00BF6624&
   Caption         =   "Comisiones x Vendedor"
   ClientHeight    =   11940
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   21210
   LinkTopic       =   "Form1"
   ScaleHeight     =   11940
   ScaleWidth      =   21210
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton Command3 
      Caption         =   "Enviar Seleccion en 0's"
      Height          =   390
      Left            =   11475
      TabIndex        =   30
      Top             =   2475
      Width           =   2340
   End
   Begin VB.CommandButton Command2 
      Caption         =   "Regresar Seleccion"
      Height          =   390
      Left            =   8925
      TabIndex        =   29
      Top             =   6525
      Width           =   2340
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Enviar Seleccion"
      Height          =   390
      Left            =   8925
      TabIndex        =   28
      Top             =   2475
      Width           =   2340
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00BF6624&
      Caption         =   "Orden:"
      ForeColor       =   &H8000000E&
      Height          =   1215
      Left            =   11550
      TabIndex        =   23
      Top             =   675
      Width           =   4140
      Begin VB.OptionButton optCli 
         BackColor       =   &H00BF6624&
         Caption         =   "Cliente,Tipo y Num Fac"
         ForeColor       =   &H8000000E&
         Height          =   195
         Left            =   675
         TabIndex        =   25
         Top             =   750
         Width           =   2190
      End
      Begin VB.OptionButton optFac 
         BackColor       =   &H00BF6624&
         Caption         =   "Tipo y Num Fac"
         ForeColor       =   &H8000000E&
         Height          =   195
         Left            =   675
         TabIndex        =   24
         Top             =   375
         Value           =   -1  'True
         Width           =   2190
      End
   End
   Begin VB.TextBox txtTotal 
      Alignment       =   2  'Center
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   18345
      TabIndex        =   17
      Top             =   11025
      Width           =   1275
   End
   Begin VB.CommandButton btnImprimir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Imprimir"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   2940
      MaskColor       =   &H8000000D&
      Picture         =   "frmComisionesxVendedor.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   14
      ToolTipText     =   "Imprimir"
      Top             =   5
      Width           =   735
   End
   Begin VB.CommandButton btnMostrar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Mostrar"
      CausesValidation=   0   'False
      DragIcon        =   "frmComisionesxVendedor.frx":08CA
      Height          =   735
      Left            =   8400
      MaskColor       =   &H8000000D&
      Picture         =   "frmComisionesxVendedor.frx":1194
      Style           =   1  'Graphical
      TabIndex        =   13
      ToolTipText     =   "Imprimir"
      Top             =   1125
      Width           =   735
   End
   Begin VB.CommandButton btnNuevo 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Nuevo"
      Height          =   735
      Left            =   -75
      Picture         =   "frmComisionesxVendedor.frx":1A5E
      Style           =   1  'Graphical
      TabIndex        =   12
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnBuscar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Buscar"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   675
      Picture         =   "frmComisionesxVendedor.frx":2328
      Style           =   1  'Graphical
      TabIndex        =   11
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnGuardar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Guardar"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   1440
      Picture         =   "frmComisionesxVendedor.frx":2785
      Style           =   1  'Graphical
      TabIndex        =   10
      Top             =   5
      Width           =   735
   End
   Begin VB.CommandButton btnSalir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Salir"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   4725
      Picture         =   "frmComisionesxVendedor.frx":2D70
      Style           =   1  'Graphical
      TabIndex        =   9
      Top             =   5
      Width           =   735
   End
   Begin VB.CommandButton btnBorrar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Eliminar"
      Height          =   735
      Left            =   2160
      Picture         =   "frmComisionesxVendedor.frx":328B
      Style           =   1  'Graphical
      TabIndex        =   8
      Top             =   5
      Width           =   735
   End
   Begin VB.TextBox txtFolio 
      Alignment       =   2  'Center
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   18195
      TabIndex        =   4
      Top             =   1275
      Width           =   1275
   End
   Begin FPSpreadADO.fpSpread sprCom1 
      Height          =   3315
      Left            =   150
      TabIndex        =   3
      Top             =   2925
      Width           =   19365
      _Version        =   524288
      _ExtentX        =   34158
      _ExtentY        =   5847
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
      MaxCols         =   14
      MaxRows         =   1
      SpreadDesigner  =   "frmComisionesxVendedor.frx":3714
   End
   Begin VB.TextBox txtVen 
      Alignment       =   2  'Center
      Height          =   315
      Left            =   1275
      TabIndex        =   0
      Top             =   1425
      Width           =   915
   End
   Begin MSComCtl2.DTPicker dtpFecha 
      Height          =   315
      Left            =   18225
      TabIndex        =   15
      Top             =   525
      Width           =   1215
      _ExtentX        =   2143
      _ExtentY        =   556
      _Version        =   393216
      Format          =   67502081
      CurrentDate     =   44237
   End
   Begin FPSpreadADO.fpSpread sprCom2 
      Height          =   3315
      Left            =   225
      TabIndex        =   19
      Top             =   6975
      Width           =   19365
      _Version        =   524288
      _ExtentX        =   34158
      _ExtentY        =   5847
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
      MaxCols         =   13
      MaxRows         =   1
      SpreadDesigner  =   "frmComisionesxVendedor.frx":3E9A
   End
   Begin VB.Label lblcon 
      Caption         =   "0 Pares"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   390
      Left            =   6450
      TabIndex        =   27
      Top             =   6525
      Width           =   1965
   End
   Begin VB.Label lblsin 
      Caption         =   "0 Pares"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   390
      Left            =   6375
      TabIndex        =   26
      Top             =   2475
      Width           =   1965
   End
   Begin VB.Label Label7 
      BackStyle       =   0  'Transparent
      Caption         =   "Estatus:"
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   8475
      TabIndex        =   22
      Top             =   210
      Width           =   555
   End
   Begin VB.Label lblEstatus 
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
      Height          =   255
      Left            =   9135
      TabIndex        =   21
      Top             =   150
      Width           =   2655
   End
   Begin VB.Label lblIndica 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "NUEVO"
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
      Height          =   315
      Left            =   12675
      TabIndex        =   20
      Top             =   75
      Width           =   1875
   End
   Begin VB.Label Label6 
      BackStyle       =   0  'Transparent
      Caption         =   "Total a Pagar:"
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
      Height          =   255
      Left            =   16200
      TabIndex        =   18
      Top             =   11025
      Width           =   1935
   End
   Begin VB.Label Label5 
      BackStyle       =   0  'Transparent
      Caption         =   "Fecha:"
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
      Height          =   255
      Left            =   17250
      TabIndex        =   16
      Top             =   525
      Width           =   885
   End
   Begin VB.Label Label4 
      Caption         =   "FACTURAS A PAGAR COMISION:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   390
      Left            =   225
      TabIndex        =   7
      Top             =   6525
      Width           =   5865
   End
   Begin VB.Label Label3 
      Caption         =   "FACTURAS CON COMISIONES SIN PAGAR"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   390
      Left            =   225
      TabIndex        =   6
      Top             =   2475
      Width           =   5865
   End
   Begin VB.Line Line2 
      BorderColor     =   &H80000000&
      X1              =   75
      X2              =   19725
      Y1              =   2325
      Y2              =   2325
   End
   Begin VB.Line Line1 
      X1              =   75
      X2              =   19725
      Y1              =   2250
      Y2              =   2250
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "Folio:"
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
      Height          =   255
      Left            =   17250
      TabIndex        =   5
      Top             =   1275
      Width           =   735
   End
   Begin VB.Label lblVen 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   2400
      TabIndex        =   2
      Top             =   1500
      Width           =   3840
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Vendedor:"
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
      Height          =   255
      Left            =   225
      TabIndex        =   1
      Top             =   1500
      Width           =   930
   End
End
Attribute VB_Name = "frmComisionesxVendedor"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub btnBorrar_Click()
On Error GoTo errores
If lblIndica = "NUEVO" Then
    MsgBox "Seleccione un folio de comision", vbCritical, "Error"
    Exit Sub
End If
If lblEstatus = "CANCELADA" Then
    MsgBox "El folio ya esta cancelado", vbInformation
    Exit Sub
End If
Dim resp
resp = MsgBox("Esta seguro de cancelar la comision?", vbYesNo, "CCalzado")
If resp = vbYes Then
    de.cn.BeginTrans
    de.cn.Execute "update enccomisionespagadas set estatus='C',fechaCancel='" & FechaYHoraServidor & "',usuariocancel='" & varUsuario & "' where folio=" & txtFolio & ""
    de.cn.CommitTrans
    MsgBox "Cancelado correctamene", vbInformation, "CCalzado"
End If
btnNuevo_Click
Exit Sub

errores:
de.cn.RollbackTrans
MsgBox Err.Description, vbCritical, "Error"

End Sub

Private Sub btnBuscar_Click()
 frmConsultaRelacionComisiones.Show 1


    
    txtFolio = varFolioAyuda

    txtFolio_Validate True
End Sub

Private Sub btnGuardar_Click()
On Error GoTo errores
If lblIndica <> "NUEVO" Then
    MsgBox "Las comisiones estan en modo de consulta. no puede agregar mas pagos", vbCritical, "Error"
    Exit Sub
End If
If sprCom2.MaxRows = 0 Then
    MsgBox "No hay comisiones x pagar", vbCritical, "Error"
    Exit Sub
End If
Dim varFolio
Dim rs As ADODB.Recordset
Set rs = New ADODB.Recordset
de.cn.BeginTrans
rs.Open "select isnull(max(folio), 0) + 1  as Folio from enccomisionespagadas", de.cn, adOpenKeyset, adLockReadOnly


varFolio = rs!folio
de.cn.Execute "insert enccomisionespagadas values(" & varFolio & ",'" & FechaFormatoSQL(dtpFecha) & "'," & txtVen & ",  '" & varUsuario & "', '" & FechaYHoraServidor & "',0,'20010101','A')"
'ahora el detalle
Dim c, tipo, serie, numfactura, fechafact, fechaultimo, Pares, comisionxpar
'primero tengo ue checar que no esten en las comisiones pagadas

Dim z, v1, v2, v3, coleccion
For z = 1 To sprCom2.MaxRows
    sprCom2.Row = z
    sprCom2.Col = 1
    v1 = sprCom2.Text
    sprCom2.Col = 2
    v2 = sprCom2.Text
    sprCom2.Col = 3
    v3 = sprCom2.Text
    
    coleccion = coleccion + "'" + v1 + v2 + v3 + "'" + ","
Next z
coleccion = coleccion + "'0 0 0'"
rs.Close
rs.Open "select * from vwcomisionespagadas where  (tipo+serie+ltrim(str(numfactura)) in (" & coleccion & ")) order by tipo,serie,numfactura ", de.cn, adOpenKeyset, adLockReadOnly
If rs.RecordCount > 0 Then
    MsgBox "Algunas de las comisiones seleccionadas ya fueron pagadas ", vbCritical, "Error"
    de.cn.RollbackTrans
    Exit Sub
End If
coleccion = ""
For c = 1 To sprCom2.MaxRows
    sprCom2.Row = c
    sprCom2.Col = 1
    varTipo = sprCom2.Text
    sprCom2.Col = 2
    varSerie = sprCom2.Text
    sprCom2.Col = 3
    varNumFactura = sprCom2.Text
    sprCom2.Col = 5
    varfechaf = FechaFormatoSQL(sprCom2.Text)
    sprCom2.Col = 8
    varfechaultimo = FechaFormatoSQL(sprCom2.Text)
    sprCom2.Col = 10
    varPares = sprCom2.Text
    sprCom2.Col = 11
    varcomisionxpar = sprCom2.Text
    coleccion = coleccion + "("
    If c < sprCom2.MaxRows Then
        coleccion = coleccion + "" & varFolio & ",'" & varTipo & "','" & varSerie & "'," & varNumFactura & ",'" & varfechaf & "','" & varfechaultimo & "'," & varPares & "," & varcomisionxpar & "),"
    Else
        coleccion = coleccion + "" & varFolio & ",'" & varTipo & "','" & varSerie & "'," & varNumFactura & ",'" & varfechaf & "','" & varfechaultimo & "'," & varPares & "," & varcomisionxpar & ")"
    End If

    
Next c
    
    de.cn.Execute "insert into detcomisionespagadas values " & coleccion & " "
    




de.cn.CommitTrans
MsgBox "Registros Generado Correctamente"
btnNuevo_Click
arComision.DataControl1.ConnectionString = de.cn.ConnectionString
arComision.DataControl1.Source = "select * from vwcomisiones where folio=" & varFolio & ""
arComision.Show


Exit Sub

errores:

MsgBox Err.Description
de.cn.RollbackTrans

End Sub

Private Sub btnImprimir_Click()
If lblIndica = "NUEVO" Then
    MsgBox "Seleccione un folio de comision", vbCritical, "Error"
    Exit Sub
End If
arComision.DataControl1.ConnectionString = de.cn.ConnectionString
arComision.DataControl1.Source = "select * from vwcomisiones where folio=" & txtFolio & ""
arComision.Show
End Sub

Private Sub btnMostrar_Click()
Dim sumSin
sumSin = 0
If lblIndica <> "NUEVO" Then
    MsgBox "Esta en modo de consulta. Presione Nuevo para continuar con pago de comisiones", vbInformation, "Verifique"
    Exit Sub
End If
sprCom1.MaxRows = 0
sprCom2.MaxRows = 0
lblcon = "0 Pares"
Dim rs As ADODB.Recordset
Set rs = New ADODB.Recordset
If optFac Then
    rs.Open "set dateformat dmy Select * from vwComisionessinpagar where vendedor=" & txtVen & " order by tipo,serie,numfactura ", de.cn, adOpenKeyset, adLockReadOnly
Else
     rs.Open "set dateformat dmy Select * from vwComisionessinpagar where vendedor=" & txtVen & " order by cliente,tipo,serie,numfactura ", de.cn, adOpenKeyset, adLockReadOnly
End If
sprCom1.MaxRows = rs.RecordCount
Dim x
For x = 1 To rs.RecordCount
sprCom1.Row = x
sprCom1.Col = 1
sprCom1.Text = rs!tipo
sprCom1.Col = 2
sprCom1.Text = rs!serie
sprCom1.Col = 3
sprCom1.Text = rs!numfactura
sprCom1.Col = 4
sprCom1.Text = Format(rs!Total, "###,##0.00")
sprCom1.Col = 5
sprCom1.Text = Str(rs!Fechaemision)
sprCom1.Col = 6
sprCom1.Text = Str(rs!cvecliente)
sprCom1.Col = 7
sprCom1.Text = rs!cliente
sprCom1.Col = 8
sprCom1.Text = Str(rs!ultimopago)
sprCom1.Col = 9
sprCom1.Text = Str(rs!ultimopago - rs!Fechaemision)

sprCom1.Col = 10
sprCom1.Text = Str(rs!Pares)
sumSin = sumSin + rs!Pares
sprCom1.Col = 11
sprCom1.Text = Format(rs!comisionxpar, "###,##0.00")
sprCom1.Col = 12
sprCom1.Text = Format(rs!Pares * rs!comisionxpar, "###,##0.00")




rs.MoveNext



Next x
lblsin = Format(sumSin, "###,##0") + " Pares"
rs.Close
End Sub

Private Sub btnNuevo_Click()
txtVen = ""
lblVen = ""
sprCom1.MaxRows = 0
sprCom2.MaxRows = 0
lblIndica = "NUEVO"
lblEstatus = ""
dtpFecha.Value = Date
txtFolio = ""
txttotal = ""
lblsin = " 0 Pares"
lblcon = "0 Pares"
txtVen.SetFocus
End Sub


Private Sub Command1_Click()
Dim p, ren, pr

If lblIndica <> "NUEVO" Then
    MsgBox "Las comisiones estan en modo de consulta. no puede agregar mas pagos", vbCritical, "Error"
    Exit Sub
End If
    'todo el bloque
    If sprCom1.IsBlockSelected Or sprCom1.SelectionCount Then
    
    '
        For p = 0 To sprCom1.SelectionCount - 1
            sprCom1.GetSelection x, c, r, C2, r2
            For ren = r To r2
                sprCom1.Row = ren
                sprCom2.MaxRows = sprCom2.MaxRows + 1
                sprCom2.Row = sprCom2.MaxRows
                For pr = 1 To 12
                    sprCom1.Col = pr
                    sprCom2.Col = pr
                    sprCom2.Text = sprCom1.Text
        
                Next pr
                
                
                
                
            
            Next ren
            sumaComisiones
   
            sprCom1.DeleteRows r, (r2 - r + 1)
            
            
            sprCom1.MaxRows = sprCom1.MaxRows - (r2 - r + 1)
        Next p
    End If
    Dim sumSin
sumSin = 0
Dim xk
For xk = 1 To sprCom1.MaxRows
    sprCom1.Row = xk
    sprCom1.Col = 10
    sumSin = sumSin + CDbl(sprCom1.Text)
    
Next xk
    lblsin = Format(sumSin, "###,##0") + " Pares"
End Sub

Private Sub Command2_Click()
Dim p, ren, pr
If lblIndica <> "NUEVO" Then
    MsgBox "Las comisiones estan en modo de consulta. no puede agregar mas pagos", vbCritical, "Error"
    Exit Sub
End If
    'todo el bloque
    If sprCom2.IsBlockSelected Or sprCom2.SelectionCount Then
    
    '
        For p = 0 To sprCom2.SelectionCount - 1
            sprCom2.GetSelection x, c, r, C2, r2
           sprCom2.DeleteRows r, (r2 - r + 1)
            
            
            sprCom2.MaxRows = sprCom2.MaxRows - (r2 - r + 1)
            
            
        Next p
    End If
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    Dim z, v1, v2, v3
        For z = 1 To sprCom2.MaxRows
            sprCom2.Row = z
            sprCom2.Col = 1
            v1 = sprCom2.Text
            sprCom2.Col = 2
            v2 = sprCom2.Text
            sprCom2.Col = 3
            v3 = sprCom2.Text
            
            coleccion = coleccion + "'" + v1 + v2 + v3 + "'" + ","
        Next z
            coleccion = coleccion + "'0 0 0'"
        If optFac Then
            rs.Open "set dateformat dmy Select * from vwComisionessinpagar where vendedor=" & txtVen & " and (tipo+serie+ltrim(str(numfactura)) not in (" & coleccion & ")) order by tipo,serie,numfactura ", de.cn, adOpenKeyset, adLockReadOnly
        Else
            rs.Open "set dateformat dmy Select * from vwComisionessinpagar where vendedor=" & txtVen & " and (tipo+serie+ltrim(str(numfactura)) not in (" & coleccion & ")) order by cliente,tipo,serie,numfactura ", de.cn, adOpenKeyset, adLockReadOnly
        End If
        sprCom1.MaxRows = 0
        sprCom1.MaxRows = rs.RecordCount
        Dim xZ
        For xZ = 1 To rs.RecordCount
            sprCom1.Row = xZ
            sprCom1.Col = 1
            sprCom1.Text = rs!tipo
            sprCom1.Col = 2
            sprCom1.Text = rs!serie
            sprCom1.Col = 3
            sprCom1.Text = rs!numfactura
            sprCom1.Col = 4
            sprCom1.Text = Format(rs!Total, "###,##0.00")
            sprCom1.Col = 5
            sprCom1.Text = Str(rs!Fechaemision)
            sprCom1.Col = 6
            sprCom1.Text = Str(rs!cvecliente)
            sprCom1.Col = 7
            sprCom1.Text = rs!cliente
            sprCom1.Col = 8
            sprCom1.Text = Str(rs!ultimopago)
            sprCom1.Col = 9
            sprCom1.Text = Str(rs!ultimopago - rs!Fechaemision)
            
            sprCom1.Col = 10
            sprCom1.Text = Str(rs!Pares)
            sumSin = sumSin + rs!Pares
            sprCom1.Col = 11
            sprCom1.Text = Format(rs!comisionxpar, "###,##0.00")
            sprCom1.Col = 12
            sprCom1.Text = Format(rs!Pares * rs!comisionxpar, "###,##0.00")
        
        
        
        
        rs.MoveNext
        Next xZ
        lblsin = Format(sumSin, "###,##0") + " Pares"
        rs.Close
        sumaComisiones
    
End Sub

Private Sub Command3_Click()
Dim p, ren, pr
If lblIndica <> "NUEVO" Then
    MsgBox "Las comisiones estan en modo de consulta. no puede agregar mas pagos", vbCritical, "Error"
    Exit Sub
End If
    'todo el bloque
    If sprCom1.IsBlockSelected Or sprCom1.SelectionCount Then
    
    '
        For p = 0 To sprCom1.SelectionCount - 1
            sprCom1.GetSelection x, c, r, C2, r2
            For ren = r To r2
                sprCom1.Row = ren
                sprCom2.MaxRows = sprCom2.MaxRows + 1
                sprCom2.Row = sprCom2.MaxRows
                For pr = 1 To 10
                    sprCom1.Col = pr
                    sprCom2.Col = pr
                    sprCom2.Text = sprCom1.Text
        
                Next pr
                sprCom2.Col = 11
                sprCom2.Text = "0.00"
                sprCom2.Col = 12
                sprCom2.Text = "0.00"
                
                
                
            
            Next ren
            sumaComisiones
   
            sprCom1.DeleteRows r, (r2 - r + 1)
            
            
            sprCom1.MaxRows = sprCom1.MaxRows - (r2 - r + 1)
        Next p
    End If
Dim sumSin
sumSin = 0
Dim xk
For xk = 1 To sprCom1.MaxRows
    sprCom1.Row = xk
    sprCom1.Col = 10
    sumSin = sumSin + CDbl(sprCom1.Text)
    
Next xk
    lblsin = Format(sumSin, "###,##0") + " Pares"
End Sub

Private Sub Form_Load()
dtpFecha.Value = Date


End Sub

Private Sub sprCom1_ButtonClicked(ByVal Col As Long, ByVal Row As Long, ByVal ButtonDown As Integer)
If lblIndica <> "NUEVO" Then
    MsgBox "Las comisiones estan en modo de consulta. no puede agregar mas pagos", vbCritical, "Error"
    Exit Sub
End If

If Col = 13 Then
    
  
    
    'fin de todo el bloque

        sprCom2.MaxRows = sprCom2.MaxRows + 1
        Dim xr
        sprCom2.Row = sprCom2.MaxRows
        sprCom1.Row = Row
        For xr = 1 To 12
            sprCom1.Col = xr
            sprCom2.Col = xr
            sprCom2.Text = sprCom1.Text
        
        Next xr
        
        sprCom1.DeleteRows Row, 1
        sprCom1.MaxRows = sprCom1.MaxRows - 1
  
    sumaComisiones
End If
If Col = 14 Then

    sprCom2.MaxRows = sprCom2.MaxRows + 1
    'Dim r
    sprCom2.Row = sprCom2.MaxRows
    sprCom1.Row = Row
    For r = 1 To 10
        sprCom1.Col = r
        sprCom2.Col = r
        sprCom2.Text = sprCom1.Text
    
    Next r
    sprCom2.Col = 11
    sprCom2.Text = "0.00"
    sprCom2.Col = 12
    sprCom2.Text = "0.00"
    
    sprCom1.DeleteRows Row, 1
    sprCom1.MaxRows = sprCom1.MaxRows - 1
    sumaComisiones
End If

'poner pares
Dim sumSin
sumSin = 0
Dim xk
For xk = 1 To sprCom1.MaxRows
    sprCom1.Row = xk
    sprCom1.Col = 10
    sumSin = sumSin + CDbl(sprCom1.Text)
    
Next xk
    lblsin = Format(sumSin, "###,##0") + " Pares"
    
End Sub

Private Sub sumaComisiones()
    Dim x, sumCon
    Dim Total
    sumacon = 0
    Total = 0
    For x = 1 To sprCom2.MaxRows
        sprCom2.Col = 12
        sprCom2.Row = x
        Total = Total + CDbl(sprCom2.Text)
        sprCom2.Col = 10
        sumCon = sumCon + CDbl(sprCom2.Text)
    Next x
    txttotal = Format(Total, "###,###,##0.00")
    lblcon = Format(sumCon, "###,##0") + " Pares"
End Sub

Private Sub sprCom2_ButtonClicked(ByVal Col As Long, ByVal Row As Long, ByVal ButtonDown As Integer)
Dim sumSin
sumSin = 0
If Col = 13 Then
        Dim rs As ADODB.Recordset
        Set rs = New ADODB.Recordset
        If lblIndica <> "NUEVO" Then
            MsgBox "Esta en modo de consulta. Presione Nuevo para continuar con pago de comisiones", vbInformation, "Verifique"
            Exit Sub
        End If
        
        sprCom1.MaxRows = 0
        
        
        Dim coleccion
        coleccion = ""
        sprCom2.DeleteRows Row, 1
        sprCom2.MaxRows = sprCom2.MaxRows - 1
        Dim z, v1, v2, v3
        For z = 1 To sprCom2.MaxRows
            sprCom2.Row = z
            sprCom2.Col = 1
            v1 = sprCom2.Text
            sprCom2.Col = 2
            v2 = sprCom2.Text
            sprCom2.Col = 3
            v3 = sprCom2.Text
            
            coleccion = coleccion + "'" + v1 + v2 + v3 + "'" + ","
        Next z
            coleccion = coleccion + "'0 0 0'"
        If optFac Then
            rs.Open "set dateformat dmy Select * from vwComisionessinpagar where vendedor=" & txtVen & " and (tipo+serie+ltrim(str(numfactura)) not in (" & coleccion & ")) order by tipo,serie,numfactura ", de.cn, adOpenKeyset, adLockReadOnly
        Else
            rs.Open "set dateformat dmy Select * from vwComisionessinpagar where vendedor=" & txtVen & " and (tipo+serie+ltrim(str(numfactura)) not in (" & coleccion & ")) order by cliente,tipo,serie,numfactura ", de.cn, adOpenKeyset, adLockReadOnly
        End If
        sprCom1.MaxRows = 0
        sprCom1.MaxRows = rs.RecordCount
        Dim x
        For x = 1 To rs.RecordCount
            sprCom1.Row = x
            sprCom1.Col = 1
            sprCom1.Text = rs!tipo
            sprCom1.Col = 2
            sprCom1.Text = rs!serie
            sprCom1.Col = 3
            sprCom1.Text = rs!numfactura
            sprCom1.Col = 4
            sprCom1.Text = Format(rs!Total, "###,##0.00")
            sprCom1.Col = 5
            sprCom1.Text = Str(rs!Fechaemision)
            sprCom1.Col = 6
            sprCom1.Text = Str(rs!cvecliente)
            sprCom1.Col = 7
            sprCom1.Text = rs!cliente
            sprCom1.Col = 8
            sprCom1.Text = Str(rs!ultimopago)
            sprCom1.Col = 9
            sprCom1.Text = Str(rs!ultimopago - rs!Fechaemision)
            
            sprCom1.Col = 10
            sprCom1.Text = Str(rs!Pares)
            sumSin = sumSin + rs!Pares
            sprCom1.Col = 11
            sprCom1.Text = Format(rs!comisionxpar, "###,##0.00")
            sprCom1.Col = 12
            sprCom1.Text = Format(rs!Pares * rs!comisionxpar, "###,##0.00")
        
        
        
        
        rs.MoveNext
        Next x
        lblsin = Format(sumSin, "###,##0") + " Pares"
        rs.Close
        sumaComisiones
End If

End Sub

Private Sub txtFolio_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then txtFolio_Validate True
End Sub

Private Sub txtFolio_Validate(Cancel As Boolean)
If txtFolio = "" Then
sprCom1.MaxRows = 0
sprCom2.MaxRows = 0
txtVen = ""
lblVen = ""
Exit Sub
End If

Dim rs As New ADODB.Recordset
Set rs = New ADODB.Recordset
rs.Open "Select * from vwcomisiones where folio= " & txtFolio & " order by tipo,serie,numfactura", de.cn, adOpenKeyset, adLockReadOnly
Dim x
sprCom1.MaxRows = 0
sprCom2.MaxRows = 0
If rs.RecordCount > 0 Then
txtVen = rs!cvevendedor
txtVen_Validate True
If rs!Estatus = "A" Then
    lblEstatus = "ACTIVA"
Else
    lblEstatus = "CANCELADA"
End If
lblIndica = "CONSULTA"
dtpFecha = rs!Fecha
sprCom2.MaxRows = 0
sprCom2.MaxRows = rs.RecordCount
For x = 1 To rs.RecordCount
    sprCom2.Row = x
    sprCom2.Col = 1
    sprCom2.Text = rs!tipo
    sprCom2.Col = 2
    sprCom2.Text = rs!serie
    sprCom2.Col = 3
    sprCom2.Text = rs!numfactura
    sprCom2.Col = 4
    sprCom2.Text = Format(rs!Total, "###,##0.00")
    sprCom2.Col = 5
    sprCom2.Text = Str(rs!fechafact)
    sprCom2.Col = 6
    sprCom2.Text = Str(rs!cvecliente)
    sprCom2.Col = 7
    sprCom2.Text = rs!cliente
    sprCom2.Col = 8
    sprCom2.Text = Str(rs!fechaultimoabono)
    sprCom2.Col = 9
    sprCom2.Text = Str(rs!fechaultimoabono - rs!fechafact)
    
    sprCom2.Col = 10
    sprCom2.Text = Str(rs!Pares)
    sprCom2.Col = 11
    sprCom2.Text = Format(rs!comisionxpar, "###,##0.00")
    sprCom2.Col = 12
    sprCom2.Text = Format(rs!Pares * rs!comisionxpar, "###,##0.00")
    rs.MoveNext
Next x
rs.Close
sumaComisiones
Else
    MsgBox "Folio No encontrado", vbCritical, "Error"
    btnNuevo_Click
End If




End Sub

Private Sub txtVen_Change()
lblVen = ""
sprCom1.MaxRows = 0
sprCom2.MaxRows = 0

End Sub

Private Sub txtVen_KeyPress(KeyAscii As Integer)
On Error GoTo error
    If KeyAscii = 13 Then
        If Trim(txtVen) = "" Then
            varAyudaCatalogo = "Vendedores"
            frmAyudaCatalogos.Show 1
            txtVen = varcveAyuda
        End If
        
        txtVen_Validate True
        'btnImprimir.SetFocus: Exit Sub
    End If
    
    ValidaSoloEntero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtVen_Validate(Cancel As Boolean)
 On Error GoTo error
    If Trim(txtVen) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select * from vendedores where cvevendedor = " & Val(txtVen), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtVen = rs!cvevendedor
        lblVen = rs!vendedor
        btnMostrar.SetFocus
    Else
        MsgBox "No existe vendedor con la clave indicada", vbCritical, "Mensaje"
        txtVen = ""
        lblVen = ""
        sprCom1.MaxRows = 0
        sprCom2.MaxRows = 0
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

