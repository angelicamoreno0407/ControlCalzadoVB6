VERSION 5.00
Begin VB.Form frmImpCumpleaños 
   BackColor       =   &H8000000D&
   Caption         =   "Cumpleaños del mes"
   ClientHeight    =   3330
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   5145
   LinkTopic       =   "Form1"
   ScaleHeight     =   3330
   ScaleWidth      =   5145
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton btnImprimir 
      Caption         =   "Imprimir"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   1650
      TabIndex        =   2
      Top             =   2100
      Width           =   1515
   End
   Begin VB.TextBox txtMes 
      Alignment       =   2  'Center
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   540
      Left            =   1725
      TabIndex        =   1
      Top             =   1350
      Width           =   1365
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Cumpleaños del mes:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000E&
      Height          =   840
      Left            =   600
      TabIndex        =   0
      Top             =   450
      Width           =   3765
   End
End
Attribute VB_Name = "frmImpCumpleaños"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False


Private Sub btnImprimir_Click()
    If Val(Me.txtMes) < 1 Or Val(Me.txtMes) > 12 Then MsgBox "Mes no valido", vbCritical, "Error": Exit Sub
    With arImpCumpleaños
        .DataControl1.ConnectionString = de.cn.ConnectionString
        .DataControl1.Source = "set dateformat dmy SELECT * FROM vwcumpleaños WHERE MONTH(fnacimiento) = " & Me.txtMes & "  ORDER BY DAY(fnacimiento) ASC"
        .lblMes = MonthName(Val(Me.txtMes))
        .Show
    End With
End Sub

Private Sub txtmes_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then Me.btnImprimir.SetFocus Else ValidaSoloEntero KeyAscii
End Sub
