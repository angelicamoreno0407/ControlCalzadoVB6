VERSION 5.00
Begin VB.Form frmLisAhorro 
   BackColor       =   &H8000000D&
   Caption         =   "Listado de Ahorro"
   ClientHeight    =   3600
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   4680
   LinkTopic       =   "Form1"
   ScaleHeight     =   3600
   ScaleWidth      =   4680
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton Command1 
      Caption         =   "Imprimir"
      Height          =   390
      Left            =   1200
      TabIndex        =   4
      Top             =   2700
      Width           =   2115
   End
   Begin VB.OptionButton Option2 
      BackColor       =   &H8000000D&
      Caption         =   "Listado Ahorro Acumulado y Saldos"
      ForeColor       =   &H00FFFFFF&
      Height          =   315
      Left            =   375
      TabIndex        =   3
      Top             =   1950
      Width           =   2865
   End
   Begin VB.OptionButton Option1 
      BackColor       =   &H8000000D&
      Caption         =   "Listado Ahorro"
      ForeColor       =   &H00FFFFFF&
      Height          =   315
      Left            =   375
      TabIndex        =   2
      Top             =   1425
      Width           =   2115
   End
   Begin VB.TextBox txtAño 
      Height          =   465
      Left            =   1350
      TabIndex        =   0
      Top             =   300
      Width           =   1890
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Año:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   390
      Left            =   600
      TabIndex        =   1
      Top             =   375
      Width           =   615
   End
End
Attribute VB_Name = "frmLisAhorro"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Command1_Click()
If Trim(txtAño) = "" Or IsNumeric(txtAño) = False Then
    MsgBox "Seleccione Año Valido", vbExclamation, "CCalzado"
    
End If
If Option1 Then
    arListadoAhorro.lblaño = txtAño
    arListadoAhorro.DataControl1.Connection = de.cn
    arListadoAhorro.DataControl1.Source = "Select * from vwlistadoahorro where anio_hist=" & txtAño & " order by emp_hist"
    arListadoAhorro.Show
End If
If Option2 Then
    arListadoAhorroAcumulado.lblaño = txtAño
    arListadoAhorroAcumulado.DataControl1.Connection = de.cn
    arListadoAhorroAcumulado.DataControl1.Source = "Select vwlistadoahorro.*,vwlistadoahorro.ahorro-vwlistadoahorro.retiro as diferencia from vwlistadoahorro where vwlistadoahorro.anio_hist=" & txtAño & " order by vwlistadoahorro.cvedepartamento, vwlistadoahorro.emp_hist"
    
    arListadoAhorroAcumulado.Show
End If
End Sub

Private Sub Form_Load()
txtAño = Year(Date)

End Sub
