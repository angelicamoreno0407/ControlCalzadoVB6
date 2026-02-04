VERSION 5.00
Object = "{F856EC8B-F03C-4515-BDC6-64CBD617566A}#8.0#0"; "fpSPR80.OCX"
Begin VB.Form frmCalendario 
   BackColor       =   &H00BF6624&
   Caption         =   "Calendario para Estadisticas"
   ClientHeight    =   7695
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   10080
   LinkTopic       =   "Form1"
   ScaleHeight     =   7695
   ScaleWidth      =   10080
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton Command3 
      Caption         =   "Mostrar Calendario"
      Height          =   540
      Left            =   3000
      TabIndex        =   6
      Top             =   225
      Width           =   915
   End
   Begin VB.TextBox txtAño 
      Alignment       =   2  'Center
      Height          =   375
      Left            =   1560
      TabIndex        =   4
      Top             =   225
      Width           =   1275
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Borrar Calendario"
      Height          =   540
      Left            =   7725
      TabIndex        =   3
      Top             =   2475
      Width           =   1665
   End
   Begin VB.CommandButton btnGuardar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Guardar"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   7725
      Picture         =   "frmCalendario.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   150
      Width           =   735
   End
   Begin VB.CommandButton Command2 
      Caption         =   "Auto Completar Según SEM 1"
      Height          =   540
      Left            =   7725
      TabIndex        =   1
      Top             =   1725
      Width           =   1665
   End
   Begin FPSpreadADO.fpSpread spr 
      Height          =   6540
      Left            =   525
      TabIndex        =   0
      Top             =   975
      Width           =   6765
      _Version        =   524288
      _ExtentX        =   11933
      _ExtentY        =   11536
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
      MaxCols         =   2
      MaxRows         =   53
      SpreadDesigner  =   "frmCalendario.frx":05EB
   End
   Begin VB.Label Label10 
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
      ForeColor       =   &H8000000E&
      Height          =   195
      Left            =   600
      TabIndex        =   5
      Top             =   360
      Width           =   975
   End
End
Attribute VB_Name = "frmCalendario"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub btnGuardar_Click()
de.cn.Execute "delete from calendario where año=" & txtAño & ""
For x = 1 To 53
        fecha1 = ""
        fecha2 = ""
        
        spr.Row = x
        spr.Col = 1
        If spr.Text <> "" Then
            fecha1 = FechaFormatoSQL(spr.Text)
        End If
        spr.Col = 2
        If spr.Text <> "" Then
            fecha2 = FechaFormatoSQL(spr.Text)
        End If
    If fecha1 <> "" And fecha2 <> "" Then
        de.cn.Execute "insert into calendario values(" & txtAño & "," & x & ",'" & fecha1 & "','" & fecha2 & "')"
    End If
Next x
MsgBox "Generado Correctamente", vbInformation, "Guardar"

End Sub

Private Sub Command1_Click()
de.cn.Execute "delete from calendario where año=" & txtAño & ""
MsgBox "Eliminado Correctamente", vbInformation, "Guardar"
spr.MaxRows = 0
spr.MaxRows = 53
End Sub

Private Sub Command2_Click()
spr.Row = 1
spr.Col = 1
fecha1 = spr.Text
spr.Col = 2
fecha2 = spr.Text
If fecha1 = "" Or fecha2 = "" Then
    MsgBox "Seleccione una fecha valida"
    Exit Sub
    
End If
    For x = 2 To 52
        fechafinal = spr.Text
        spr.Row = x
        spr.Col = 1
        spr.Text = DateAdd("d", 1, fechafinal)
        spr.Col = 2
        spr.Text = DateAdd("d", 7, fechafinal)
        
        
    Next x
    
End Sub

Private Sub Command3_Click()
Muestra
End Sub

Private Sub Form_Load()
txtAño = Year(Date)
Muestra
End Sub
Private Sub Muestra()
Dim rs As ADODB.Recordset
Set rs = New ADODB.Recordset
rs.Open "set dateformat dmy Select * from calendario where año=" & txtAño & " order by semana", de.cn, adOpenKeyset, adLockReadOnly
spr.MaxRows = 0
spr.MaxRows = 53
For x = 1 To rs.RecordCount
    spr.Row = x
    spr.Col = 1
    spr.Text = CDate(rs!fecha1)
    spr.Col = 2
    spr.Text = CDate(rs!fecha2)
    rs.MoveNext
Next x
End Sub

Private Sub txtAño_Change()
spr.MaxRows = 0
spr.MaxRows = 53
End Sub
