VERSION 5.00
Object = "{F856EC8B-F03C-4515-BDC6-64CBD617566A}#8.0#0"; "fpSPR80.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmRetiroAhorro 
   BackColor       =   &H8000000D&
   Caption         =   "Retiro de Ahorro"
   ClientHeight    =   7110
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   18015
   LinkTopic       =   "Form1"
   ScaleHeight     =   7110
   ScaleWidth      =   18015
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame3 
      BackColor       =   &H8000000D&
      Caption         =   "Acumulado de Ahorro"
      ForeColor       =   &H8000000E&
      Height          =   6165
      Left            =   6450
      TabIndex        =   4
      Top             =   150
      Width           =   10965
      Begin FPSpreadADO.fpSpread sprHist 
         Height          =   2565
         Left            =   150
         TabIndex        =   5
         Top             =   375
         Width           =   7215
         _Version        =   524288
         _ExtentX        =   12726
         _ExtentY        =   4524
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
         MaxCols         =   4
         MaxRows         =   1
         ScrollBars      =   2
         SpreadDesigner  =   "frmRetiroAhorro.frx":0000
      End
      Begin FPSpreadADO.fpSpread sprVales 
         Height          =   1890
         Left            =   225
         TabIndex        =   18
         Top             =   3975
         Width           =   10365
         _Version        =   524288
         _ExtentX        =   18283
         _ExtentY        =   3334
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
         MaxCols         =   6
         MaxRows         =   1
         ScrollBars      =   2
         SpreadDesigner  =   "frmRetiroAhorro.frx":050A
      End
      Begin VB.Label Label4 
         BackColor       =   &H8000000D&
         Caption         =   "Vales de Retiro Registrados:"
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
         Left            =   225
         TabIndex        =   19
         Top             =   3600
         Width           =   3990
      End
      Begin VB.Label Label8 
         BackColor       =   &H8000000D&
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
         Left            =   975
         TabIndex        =   13
         Top             =   4650
         Width           =   1365
      End
   End
   Begin VB.TextBox txtDesEmp 
      Alignment       =   2  'Center
      Height          =   315
      Left            =   2250
      TabIndex        =   2
      Top             =   600
      Width           =   3690
   End
   Begin VB.TextBox txtEmpleado 
      Alignment       =   2  'Center
      Height          =   315
      Left            =   1275
      TabIndex        =   1
      Top             =   600
      Width           =   840
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H8000000D&
      Caption         =   "Retiro de Ahorro"
      ForeColor       =   &H8000000E&
      Height          =   4890
      Left            =   150
      TabIndex        =   0
      Top             =   1275
      Width           =   6015
      Begin MSComCtl2.DTPicker dtpFecha 
         Height          =   390
         Left            =   3900
         TabIndex        =   16
         Top             =   300
         Width           =   1440
         _ExtentX        =   2540
         _ExtentY        =   688
         _Version        =   393216
         Format          =   66715649
         CurrentDate     =   45159
      End
      Begin VB.TextBox txtAño 
         Alignment       =   2  'Center
         Enabled         =   0   'False
         Height          =   315
         Left            =   1425
         TabIndex        =   14
         Top             =   375
         Width           =   1065
      End
      Begin VB.TextBox txtFolio 
         Alignment       =   2  'Center
         Enabled         =   0   'False
         Height          =   315
         Left            =   1425
         TabIndex        =   11
         Top             =   1050
         Width           =   1065
      End
      Begin VB.CommandButton btnRegistrar 
         BackColor       =   &H0080C0FF&
         Caption         =   "Registrar Retiro"
         Height          =   465
         Left            =   4425
         Style           =   1  'Graphical
         TabIndex        =   10
         Top             =   3150
         Width           =   1290
      End
      Begin VB.TextBox txtObservaciones 
         Height          =   615
         Left            =   1425
         TabIndex        =   9
         Top             =   1950
         Width           =   4365
      End
      Begin VB.TextBox txtCantidad 
         Alignment       =   1  'Right Justify
         Height          =   315
         Left            =   1425
         TabIndex        =   7
         Top             =   1500
         Width           =   1065
      End
      Begin VB.Label Label3 
         BackColor       =   &H8000000D&
         Caption         =   "Fecha:"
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
         Left            =   3150
         TabIndex        =   17
         Top             =   375
         Width           =   690
      End
      Begin VB.Label Label2 
         BackColor       =   &H8000000D&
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
         ForeColor       =   &H8000000E&
         Height          =   315
         Left            =   150
         TabIndex        =   15
         Top             =   450
         Width           =   840
      End
      Begin VB.Label Label5 
         BackColor       =   &H8000000D&
         Caption         =   "Folio"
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
         TabIndex        =   12
         Top             =   1125
         Width           =   840
      End
      Begin VB.Label Label7 
         BackColor       =   &H8000000D&
         Caption         =   "Observaciones"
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
         TabIndex        =   8
         Top             =   2025
         Width           =   1290
      End
      Begin VB.Label Label6 
         BackColor       =   &H8000000D&
         Caption         =   "Importe"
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
         TabIndex        =   6
         Top             =   1575
         Width           =   840
      End
   End
   Begin VB.Label Label1 
      BackColor       =   &H8000000D&
      Caption         =   "Empleado"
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
      Left            =   300
      TabIndex        =   3
      Top             =   675
      Width           =   840
   End
End
Attribute VB_Name = "frmRetiroAhorro"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub LimpiaDatos()
    txtEmpleado = ""
    'txtConcepto = ""
    txtCantidad = ""
    'txtInteres = ""
    'txtPago = ""
    txtObservaciones = ""
    sprHist.MaxRows = 0
    sprVales.MaxRows = 0
    'lblTotal = ""
    'chkInteres = 0
    'chkint = 0
End Sub

Private Sub btnRegistrar_Click()
    If Trim(txtEmpleado) = "" Then MsgBox "Ingrese la clave del empleado para continuar", vbCritical: txtEmpleado.SetFocus: Exit Sub
    'If Trim(txtConcepto) = "" Then MsgBox "Ingrese la clave del concepto para continuar", vbCritical: txtConcepto.SetFocus: Exit Sub
    If Trim(txtCantidad) = "" Then MsgBox "Ingrese la cantidad para continuar", vbCritical: txtCantidad.SetFocus: Exit Sub
    If CDbl(txtCantidad) < 0 Then
            MsgBox "No puede capturar un Retiro Negativo ", vbCritical, "Error"
            Exit Sub
        
    
    End If
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select Emp_Hist,sum(ded_hist) as ahorro,(select isnull(sum(importe),0) from RegistroRetiros where Año=" & txtAño & " and empleado=" & txtEmpleado & " ) as Retiro " & _
    "from historico where con_hist = (select num_con from conceptos where ahorro=1)" & _
    "and Anio_hist=" & txtAño & " and emp_hist = " & txtEmpleado & " group by Emp_Hist", de.cn, adOpenKeyset, adLockPessimistic
    If rs.RecordCount = 0 Then
         MsgBox "El empleado no tiene Ahorro en el Año Indicado", vbCritical: Exit Sub
        
    End If
    If (rs!ahorro - rs!retiro) < CDbl(txtCantidad) Then
        MsgBox "El monto del retiro es mayor al Saldo del ahorro. No se genero Retiro", vbInformation, "CCalzado"
        Exit Sub
    End If
        
    de.cn.Execute "insert into registroRetiros (año,empleado,importe,observaciones,fecha,fechaRegistro) values(" & txtAño & ", " & txtEmpleado & ", " & txtCantidad & ", '" & txtObservaciones & "', '" & FechaFormatoSQL(dtpFecha) & "', '" & FechaServidor & "')"
    rs.Close
    'FIN DE ACTUALIZACION DE PRESTACIONES
    MsgBox "Registro insertado con exito", vbInformation
    'ValesRegistrados
    'arValesPrestaciones.DataControl1.ConnectionString = de.cn.ConnectionString
    'arValesPrestaciones.DataControl1.Source = "select * from vwvalesprestaciones where num_con=" & txtConcepto & " and cveempleado= " & txtEmpleado & " and folio= " & txtFolio & ""
    'arValesPrestaciones.Show
    LimpiaDatos
End Sub

Private Sub Form_Load()
    sprHist.MaxRows = 0
    txtAño = Year(Date)
    dtpFecha = Date
End Sub


Private Sub sprVales_ButtonClicked(ByVal Col As Long, ByVal Row As Long, ByVal ButtonDown As Integer)
sprVales.Col = 1
sprVales.Row = Row
Dim folio
folio = sprVales.Text
arValesRetiro.DataControl1.ConnectionString = de.cn.ConnectionString
arValesRetiro.DataControl1.Source = "select * from vwvalesRetiro where  CVEempleado= " & txtEmpleado & " and folio= " & folio & ""
arValesRetiro.Show

End Sub

Private Sub txtCantidad_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 And Trim(txtCantidad) <> "" Then
        txtObservaciones.SetFocus
    End If
    ValidaSoloNumero KeyAscii
End Sub


Private Sub txtEmpleado_Change()
    txtDesEmp = ""
    sprHist.MaxRows = 0
End Sub

Private Sub txtEmpleado_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 And Trim(txtEmpleado) = "" Then
        varAyudaCatalogo = "Empleados"
        frmAyudaCatalogos.Show 1
        txtEmpleado = varcveAyuda
        txtDesEmp = varDescAyuda
        Exit Sub
    End If
    If KeyAscii = 13 And Trim(txtEmpleado) <> "" Then
        txtempleado_Validate True
        Exit Sub
    End If
    ValidaSoloEntero KeyAscii
End Sub

Private Sub txtempleado_Validate(Cancel As Boolean)
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    rs.Open "Select empleado from empleados where cveEmpleado = " & txtEmpleado, de.cn, adOpenStatic, adLockReadOnly
    If rs.RecordCount = 0 Then
        MsgBox "El empleado con la clave ingresada no existe", vbExclamation
        txtEmpleado = ""
        sprHist.MaxRows = 0
        
        Exit Sub
    End If
    Dim rsAhorro As ADODB.Recordset
    Set rsAhorro = New ADODB.Recordset
    rsAhorro.Open "select h.Anio_hist,h.Emp_Hist,sum(h.ded_hist) as ahorro " & _
",(select isnull(sum(importe),0) from RegistroRetiros where Año=h.Anio_hist and empleado=" & txtEmpleado & " ) as Retiro " & _
"from historico as h " & _
"where con_hist = (select num_con from conceptos where ahorro=1) and " & _
     "emp_hist = " & txtEmpleado & "  group by Emp_Hist,Anio_hist " & _
     " order by h.Anio_hist desc ", de.cn, adOpenKeyset, adLockPessimistic

    txtDesEmp = rs!empleado
    sprHist.MaxRows = 0
    sprHist.MaxRows = rsAhorro.RecordCount
    Dim i
    For i = 1 To rsAhorro.RecordCount
        sprHist.Row = i
        sprHist.Col = 1
        sprHist.Text = rsAhorro!Anio_hist
        sprHist.Row = i
        sprHist.Col = 2
        sprHist.Text = Format(rsAhorro!ahorro, "###,##0.00")
        sprHist.Row = i
        sprHist.Col = 3
        sprHist.Text = Format(rsAhorro!retiro, "###,##0.00")
        sprHist.Row = i
        sprHist.Col = 4
        sprHist.Text = Format(rsAhorro!ahorro - rsAhorro!retiro, "###,##0.00")
        rsAhorro.MoveNext
    Next i
    
    rsAhorro.Close
    ValesRegistrados
    txtCantidad.SetFocus
End Sub

Private Sub ValesRegistrados()
Dim rsVales As ADODB.Recordset
Set rsVales = New ADODB.Recordset

rsVales.Open "Select * from RegistroRetiros where empleado=" & txtEmpleado & " order by folio desc", de.cn, adOpenKeyset, adLockPessimistic
sprVales.MaxRows = 0
sprVales.MaxRows = rsVales.RecordCount
Dim i
For i = 1 To rsVales.RecordCount
    sprVales.Row = i
    sprVales.Col = 1
    sprVales.Text = rsVales!folio
    sprVales.Col = 2
    sprVales.Text = rsVales!año
    sprVales.Col = 3
    sprVales.Text = Format(rsVales!Fecha, "dd/mm/yyyy")
    sprVales.Col = 4
    sprVales.Text = Format(rsVales!Importe, "###,##0.00")
    sprVales.Col = 5
    sprVales.Text = rsVales!observaciones
    rsVales.MoveNext
Next i
rsVales.Close
End Sub



Private Sub txtObservaciones_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtPago.SetFocus
End Sub

