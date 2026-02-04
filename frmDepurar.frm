VERSION 5.00
Object = "{F856EC8B-F03C-4515-BDC6-64CBD617566A}#8.0#0"; "fpSPR80.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmDepurar 
   BackColor       =   &H00BF6624&
   Caption         =   "Depuración de lotes"
   ClientHeight    =   6405
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   8430
   LinkTopic       =   "Form1"
   ScaleHeight     =   6405
   ScaleWidth      =   8430
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton btnGuardar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Procesar cancelación"
      CausesValidation=   0   'False
      Height          =   825
      Left            =   6900
      Picture         =   "frmDepurar.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   12
      Top             =   5550
      Width           =   1020
   End
   Begin VB.CommandButton Command1 
      BackColor       =   &H0080C0FF&
      Caption         =   "Agregar"
      Height          =   465
      Left            =   5775
      Style           =   1  'Graphical
      TabIndex        =   11
      Top             =   975
      Width           =   1215
   End
   Begin MSComCtl2.DTPicker dtpDel 
      Height          =   315
      Left            =   2175
      TabIndex        =   9
      Top             =   1050
      Visible         =   0   'False
      Width           =   1440
      _ExtentX        =   2540
      _ExtentY        =   556
      _Version        =   393216
      Format          =   70254593
      CurrentDate     =   44405
   End
   Begin VB.TextBox txtLote 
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
      Height          =   285
      Left            =   2175
      TabIndex        =   8
      Top             =   1050
      Width           =   1440
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00BF6624&
      Caption         =   "Selección"
      ForeColor       =   &H8000000E&
      Height          =   540
      Left            =   1575
      TabIndex        =   2
      Top             =   225
      Width           =   4890
      Begin VB.OptionButton optConsultar 
         BackColor       =   &H00BF6624&
         Caption         =   "Lotes Cancelados"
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
         Height          =   240
         Left            =   2850
         TabIndex        =   4
         Top             =   225
         Width           =   1965
      End
      Begin VB.OptionButton optDepurar 
         BackColor       =   &H00BF6624&
         Caption         =   "Depurar Lotes"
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
         Height          =   240
         Left            =   300
         TabIndex        =   3
         Top             =   225
         Value           =   -1  'True
         Width           =   1890
      End
   End
   Begin FPSpreadADO.fpSpread sprConsulta 
      Height          =   3990
      Left            =   450
      TabIndex        =   1
      Top             =   1500
      Visible         =   0   'False
      Width           =   7440
      _Version        =   524288
      _ExtentX        =   13123
      _ExtentY        =   7038
      _StockProps     =   64
      DisplayRowHeaders=   0   'False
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
      ScrollBars      =   2
      SpreadDesigner  =   "frmDepurar.frx":05EB
   End
   Begin FPSpreadADO.fpSpread sprDepurar 
      Height          =   3990
      Left            =   450
      TabIndex        =   0
      Top             =   1500
      Width           =   7440
      _Version        =   524288
      _ExtentX        =   13123
      _ExtentY        =   7038
      _StockProps     =   64
      DisplayRowHeaders=   0   'False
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
      ScrollBars      =   2
      SpreadDesigner  =   "frmDepurar.frx":0B26
   End
   Begin MSComCtl2.DTPicker dtpAl 
      Height          =   315
      Left            =   4125
      TabIndex        =   10
      Top             =   1050
      Visible         =   0   'False
      Width           =   1440
      _ExtentX        =   2540
      _ExtentY        =   556
      _Version        =   393216
      Format          =   70254593
      CurrentDate     =   44405
   End
   Begin VB.Label lblDel 
      BackColor       =   &H00BF6624&
      Caption         =   "Del:"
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
      Left            =   1650
      TabIndex        =   7
      Top             =   1050
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label lblAl 
      BackColor       =   &H00BF6624&
      Caption         =   "Al:"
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
      Left            =   3825
      TabIndex        =   6
      Top             =   1050
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label1 
      BackColor       =   &H00BF6624&
      Caption         =   "Lote:"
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
      Left            =   1575
      TabIndex        =   5
      Top             =   1050
      Width           =   615
   End
End
Attribute VB_Name = "frmDepurar"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub btnGuardar_Click()
On Error GoTo errores
    Dim rsPedido As ADODB.Recordset
    Set rsPedido = New ADODB.Recordset
    varProceso = "Cancela Lote"
    frmContraseña.Show 1
    If varAutorizado <> "AUTORIZADO" Then MsgBox "Usuario no autorizado para este proceso", vbCritical:  Exit Sub
    If optConsultar.Value = True Then MsgBox "No se pueden guardar datos porque se encuentra en modo de consulta", vbCritical: Exit Sub
    If sprDepurar.MaxRows = 0 Then MsgBox "no existen datos para guardar", vbCritical: Exit Sub
    Dim i, LOTE, pedido, renglon As Integer
    de.cn.BeginTrans
    For i = 1 To sprDepurar.MaxRows
        sprDepurar.Row = i
        sprDepurar.Col = 1
        LOTE = Val(sprDepurar.Text)
        sprDepurar.Col = 3
        pedido = Val(sprDepurar.Text)
        sprDepurar.Col = 4
        renglon = Val(sprDepurar.Text)
        de.cn.Execute "insert into lotescancelados values(" & LOTE & ", " & pedido & ", " & renglon & ", " & VariablesGlobales.varUsuario & ", getdate(), COnvert(Time, getDate()))"
        de.cn.Execute "Delete from lotes where lote = " & LOTE & " and pedido = " & pedido & " and renpedido = " & renglon
        de.cn.Execute "Delete from avancesprod where lote = " & LOTE & " "
        de.cn.Execute "Update detpedidos set lotificado = 'NO', prelotificado = 'NO', estatus = 'X' where pedido = " & pedido & " and renglon = " & renglon
        rsPedido.Open "Select pedido from (Select Pedido, (Select Count(Renglon) as renglones from DetPedidos where pedido = " & pedido & " ) as totRen, (Select COunt(Renglon) from DetPedidos where Estatus = 'X' and Pedido = " & pedido & " ) cancelRen from EncPedidos where pedido = " & pedido & " ) as pedidos where totRen = cancelRen", de.cn, adOpenStatic, adLockReadOnly
        If rsPedido.RecordCount > 0 Then de.cn.Execute "Update  encpedidos set  Estatus = 'X' where pedido = " & pedido
        rsPedido.Close
    Next i
    de.cn.CommitTrans
    MsgBox "Lotes eliminados con exito", vbInformation
    sprDepurar.MaxRows = 0
    txtLote.Text = ""
    Exit Sub
errores:
    de.cn.RollbackTrans
    MsgBox Err.Description
End Sub

Private Sub Command1_Click()
    Dim rsLote As ADODB.Recordset
    Set rsLote = New ADODB.Recordset
    sprConsulta.MaxRows = 0
    If optDepurar.Value = True Then
        If Trim(txtLote.Text) = "" Then MsgBox "Ingrese el numero de lote", vbCritical: Exit Sub
        rsLote.Open "Select l.lote, e.Estilo + ' ' + c.Combinacion as producto, l.Pedido, l.RenPedido from lotes l inner join DetPedidos ep on l.Pedido = ep.Pedido and l.RenPedido = ep.Renglon inner join Productos p on ep.Producto = p.cveProducto inner join Estilos e on p.Estilo = e.cveEstilo inner join Combinaciones c on p.Combinacion = c.cveCombinacion Where l.lote = " & txtLote & " and l.lote not in (select lote from InventarioPTPorLotes) and  l.lote not in (select lote from DetKardexPT)", de.cn, adOpenStatic, adLockReadOnly
        If rsLote.RecordCount = 0 Then MsgBox " No existe el lote con esa clave o YA TIENE MOVIMIENTOS DE ALMACEN", vbCritical: Exit Sub
        rsLote.MoveFirst
        Do While Not rsLote.EOF
            sprDepurar.MaxRows = sprDepurar.MaxRows + 1
            sprDepurar.Row = sprDepurar.MaxRows
            sprDepurar.Col = 1
            sprDepurar.Text = rsLote!LOTE
            sprDepurar.Col = 2
            sprDepurar.Text = rsLote!producto
            sprDepurar.Col = 3
            sprDepurar.Text = rsLote!pedido
            sprDepurar.Col = 4
            sprDepurar.Text = rsLote!renpedido
            rsLote.MoveNext
        Loop
        txtLote.Text = ""
        txtLote.SetFocus
        rsLote.Close
    Else
        If dtpDel.Value > dtpAl.Value Then MsgBox "La fecha inicial no puede ser mayor a la fecha final", vbCritical: Exit Sub
        rsLote.Open "Select * from lotesCancelados where fecha between '" & FechaFormatoSQL(dtpDel) & "' And '" & FechaFormatoSQL(dtpAl) & "'", de.cn, adOpenStatic, adLockReadOnly
        If rsLote.RecordCount = 0 Then MsgBox "No existen lotes cancelados con el rango de fechas capturado", vbCritical: Exit Sub
        rsLote.MoveFirst
        Do While Not rsLote.EOF
            sprConsulta.MaxRows = sprConsulta.MaxRows + 1
            sprConsulta.Row = sprConsulta.MaxRows
            sprConsulta.Col = 1
            sprConsulta.Text = rsLote!lotes
            sprConsulta.Col = 2
            sprConsulta.Text = rsLote!pedido
            sprConsulta.Col = 3
            sprConsulta.Text = rsLote!renglon
            sprConsulta.Col = 4
            sprConsulta.Text = rsLote!Usuario
            sprConsulta.Col = 5
            sprConsulta.Text = rsLote!Fecha
            rsLote.MoveNext
        Loop
        rsLote.Close
    End If
End Sub

Private Sub Form_Load()
    sprDepurar.MaxRows = 0
    sprConsulta.MaxRows = 0
    dtpDel.Value = Date
    dtpAl.Value = Date
End Sub

Private Sub optConsultar_Click()
    lblDel.Visible = True
    lblAl.Visible = True
    sprConsulta.Visible = True
    dtpDel.Visible = True
    dtpAl.Visible = True
    Label1.Visible = False
    txtLote.Visible = False
    sprDepurar.Visible = False
    sprDepurar.MaxRows = 0
    txtLote.Text = ""
End Sub

Private Sub optDepurar_Click()
    lblDel.Visible = False
    lblAl.Visible = False
    sprConsulta.Visible = False
    dtpDel.Visible = False
    dtpAl.Visible = False
    Label1.Visible = True
    txtLote.Visible = True
    sprDepurar.Visible = True
    sprConsulta.MaxRows = 0
End Sub

Private Sub sprDepurar_ButtonClicked(ByVal Col As Long, ByVal Row As Long, ByVal ButtonDown As Integer)
    sprDepurar.DeleteRows sprDepurar.ActiveRow, 1
    sprDepurar.MaxRows = sprDepurar.MaxRows - 1
End Sub

Private Sub txtlote_KeyPress(KeyAscii As Integer)
    If Trim(txtLote.Text) <> "" And KeyAscii = 13 Then Command1.SetFocus: Exit Sub
    ValidaSoloEntero KeyAscii
End Sub
