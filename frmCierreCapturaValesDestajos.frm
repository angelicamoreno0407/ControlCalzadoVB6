VERSION 5.00
Object = "{F856EC8B-F03C-4515-BDC6-64CBD617566A}#8.0#0"; "fpSPR80.OCX"
Begin VB.Form frmCierreCapturaValesDestajos 
   BackColor       =   &H00BF6624&
   Caption         =   "Cierre semanal de vales de destajos"
   ClientHeight    =   7620
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   5760
   LinkTopic       =   "Form1"
   ScaleHeight     =   7620
   ScaleWidth      =   5760
   StartUpPosition =   3  'Windows Default
   Begin FPSpreadADO.fpSpread sprDet 
      Height          =   6015
      Left            =   525
      TabIndex        =   5
      Top             =   1275
      Width           =   4665
      _Version        =   524288
      _ExtentX        =   8229
      _ExtentY        =   10610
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
      SpreadDesigner  =   "frmCierreCapturaValesDestajos.frx":0000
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
      Picture         =   "frmCierreCapturaValesDestajos.frx":04B8
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   150
      Width           =   1395
   End
   Begin VB.TextBox txtSemana 
      Alignment       =   2  'Center
      Height          =   315
      Left            =   1350
      TabIndex        =   3
      Top             =   750
      Width           =   840
   End
   Begin VB.TextBox txtAño 
      Alignment       =   2  'Center
      Height          =   315
      Left            =   975
      MaxLength       =   4
      TabIndex        =   1
      Top             =   300
      Width           =   840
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
      TabIndex        =   2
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
      TabIndex        =   0
      Top             =   375
      Width           =   390
   End
End
Attribute VB_Name = "frmCierreCapturaValesDestajos"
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
    
    rs.Open "select distinct año, semana, fechacierre from valesdestajospagados where año = " & Val(txtAño) & " order by año, semana", de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        rs.MoveFirst
        With sprDet
            Do While Not rs.EOF
                .MaxRows = .MaxRows + 1
                .Row = .MaxRows
                
                .Col = 1: .Text = rs!año
                .Col = 2: .Text = rs!semana
                .Col = 3: .Text = rs!fechacierre
                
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
    
    de.cn.BeginTrans
    
    ' valido los permisos
    varProceso = "Cierre de captura vales destajos"
    frmContraseña.Show 1
    If varAutorizado <> "AUTORIZADO" Then MsgBox "Usuario sin permisos para este proceso. Proceso cancelado.", vbCritical, "Mensaje": de.cn.RollbackTrans: Exit Sub
    
    rs.Open "select * from valesdestajospagados where año = " & Val(txtAño) & " and semana = " & Val(txtSemana), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then MsgBox "La semana y año indicados ya cuentan con el proceso de cierre. Proceso cancelado.", vbCritical, "Mensaje": de.cn.RollbackTrans: Exit Sub
    rs.Close
    
    rs.Open "select * from valesdestajospagados where año = 0 and semana = 0", de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount <= 0 Then MsgBox "No existen vales asignados en la semana actual a empleados para poder generar el cierre. Proceso cancelado", vbCritical, "Mensaje": de.cn.RollbackTrans: Exit Sub
    
    de.cn.Execute "update valesdestajospagados set año = " & Val(txtAño) & ", semana = " & Val(txtSemana) & ", usuariocierra = " & varUsuarioAutorizado & ", fechacierre = '" & FechaYHoraServidor & "' where año = 0 and semana = 0"
    de.cn.CommitTrans
    
    MsgBox "Cierre realizado con éxito.", vbInformation, "Mensaje"
    LlenaSemanas
    Exit Sub
    
error:
    de.cn.RollbackTrans
    MsgBox Err.Description, vbCritical, "Error"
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
