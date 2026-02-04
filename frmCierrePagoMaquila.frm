VERSION 5.00
Object = "{F856EC8B-F03C-4515-BDC6-64CBD617566A}#8.0#0"; "fpSPR80.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmCierrePagoMaquilas 
   BackColor       =   &H00BF6624&
   Caption         =   "Cierre semanal pago a Maquilas"
   ClientHeight    =   7770
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   5760
   LinkTopic       =   "Form1"
   ScaleHeight     =   7770
   ScaleWidth      =   5760
   StartUpPosition =   3  'Windows Default
   Begin FPSpreadADO.fpSpread sprDet 
      Height          =   5340
      Left            =   525
      TabIndex        =   3
      Top             =   1950
      Width           =   4665
      _Version        =   524288
      _ExtentX        =   8229
      _ExtentY        =   9419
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
      MaxCols         =   3
      MaxRows         =   1
      SpreadDesigner  =   "frmCierrePagoMaquila.frx":0000
   End
   Begin VB.CommandButton btnProcesar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Generar cierre"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   975
      Left            =   3750
      Picture         =   "frmCierrePagoMaquila.frx":04B8
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   150
      Width           =   1395
   End
   Begin VB.TextBox txtSemana 
      Alignment       =   2  'Center
      Height          =   315
      Left            =   1350
      TabIndex        =   0
      Top             =   750
      Width           =   840
   End
   Begin VB.TextBox txtAño 
      Alignment       =   2  'Center
      Height          =   315
      Left            =   975
      MaxLength       =   4
      TabIndex        =   2
      Top             =   300
      Width           =   840
   End
   Begin MSComCtl2.DTPicker dtpFechaCorte 
      Height          =   315
      Left            =   1800
      TabIndex        =   6
      Top             =   1350
      Width           =   1365
      _ExtentX        =   2408
      _ExtentY        =   556
      _Version        =   393216
      Format          =   70713345
      CurrentDate     =   45461
   End
   Begin VB.Label Label6 
      BackStyle       =   0  'Transparent
      Caption         =   "Fecha Corte:"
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
      Left            =   525
      TabIndex        =   7
      Top             =   1425
      Width           =   1155
   End
   Begin VB.Label Label2 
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
      Height          =   240
      Left            =   525
      TabIndex        =   5
      Top             =   825
      Width           =   765
   End
   Begin VB.Label Label1 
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
      Height          =   240
      Left            =   525
      TabIndex        =   4
      Top             =   375
      Width           =   390
   End
End
Attribute VB_Name = "frmCierrePagoMaquilas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub LlenaSemanas()
    If Trim(txtAño) = "" Then Exit Sub
    
    Dim rs As adodb.Recordset
    Set rs = New adodb.Recordset
    
    sprDet.MaxRows = 0
    
    rs.Open "select distinct año, semana, fechaaplicacion from pagosMaquilas where año = " & Val(txtAño) & " order by año, semana", de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        rs.MoveFirst
        With sprDet
            Do While Not rs.EOF
                .MaxRows = .MaxRows + 1
                .Row = .MaxRows
                
                .Col = 1: .Text = rs!año
                .Col = 2: .Text = rs!semana
                .Col = 3: .Text = rs!fechaaplicacion
                
                rs.MoveNext
            Loop
        End With
    End If
End Sub

Private Sub btnProcesar_Click()
    On Error GoTo error
    
    If Trim(txtAño) = "" Then MsgBox "Indique el año", vbCritical, "Mensaje": txtAño.SetFocus: Exit Sub
    If Trim(txtSemana) = "" Then MsgBox "Indique la semana", vbCritical, "Mensaje": txtSemana.SetFocus: Exit Sub
    
    Dim rs As adodb.Recordset
    Set rs = New adodb.Recordset
    
    'primero valida que no haya precio 0
    de.cn.CommandTimeout = 0
    rs.Open "select * from PagosMaquilas where año = " & Val(txtAño) & " and semana = " & Val(txtSemana), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then MsgBox "La semana y año indicados ya cuentan con el proceso de cierre. Proceso cancelado.", vbCritical, "Mensaje": Exit Sub
    rs.Close

    
    rs.Open "select precio from vwlotespendientespagomaquilaconprecio where precio<=0 and fechaavance<='" & FechaFormatoSQL(dtpFechaCorte) & "'", de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        MsgBox "Existen estilos sin precio, No puede continuar. ", vbInformation, "CCalzado"
        rs.Close
        Exit Sub
    End If
    rs.Close
    Dim resp
    resp = MsgBox("Esta seguro?", vbYesNo, "CCalzado")
    If resp <> vbYes Then Exit Sub
    de.cn.BeginTrans
    
    de.cn.Execute "insert into pagosmaquilas select " & txtAño & "," & txtSemana & ",lote,cveproceso,cvebandaprod,'" & FechaYHoraServidor & "',totprsren,precio,totalpagar," & varUsuario & " from vwlotespendientespagomaquilaconprecio where fechaavance<='" & FechaFormatoSQL(dtpFechaCorte) & "'"
    
       de.cn.CommitTrans
    
    MsgBox "Cierre realizado con éxito.", vbInformation, "Mensaje"
    LlenaSemanas
    Exit Sub
    
error:
    de.cn.RollbackTrans
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub Form_Load()
txtAño = Year(Date)
dtpFechaCorte = Date
LlenaSemanas
'txtSemana = Week(Date)
End Sub

Private Sub Form_Resize()
    sprDet.Height = Me.Height - 3100
    sprDet.Width = Me.Width - 1100
End Sub

Private Sub txtAño_Change()
    sprDet.MaxRows = 0
End Sub

Private Sub txtAño_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then LlenaSemanas: txtSemana.SetFocus: Exit Sub
    
    ValidaSoloEntero KeyAscii
End Sub

Private Sub txtAño_Validate(Cancel As Boolean)
    If Val(txtAño) < 2020 Or Val(txtAño) > 2500 Then MsgBox "Indique una semana válida", vbInformation, "Mensaje": txtSemana = "": Exit Sub
End Sub

Private Sub txtSemana_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then btnProcesar.SetFocus: Exit Sub
    
    ValidaSoloEntero KeyAscii
End Sub

Private Sub txtSemana_Validate(Cancel As Boolean)
    If Val(txtSemana) < 1 Or Val(txtSemana) > 100 Then MsgBox "Indique una semana válida", vbInformation, "Mensaje": txtSemana = "": Exit Sub
End Sub
