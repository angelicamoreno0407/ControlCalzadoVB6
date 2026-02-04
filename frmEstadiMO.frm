VERSION 5.00
Begin VB.Form frmEstadiMO 
   BackColor       =   &H00BF6624&
   Caption         =   "Estadística de Mano de obra x par semanal"
   ClientHeight    =   3090
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   5760
   LinkTopic       =   "Form1"
   ScaleHeight     =   3090
   ScaleWidth      =   5760
   StartUpPosition =   3  'Windows Default
   Begin VB.TextBox txtAño 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   420
      Left            =   2535
      MaxLength       =   4
      TabIndex        =   6
      Top             =   150
      Width           =   1140
   End
   Begin VB.TextBox txtDel 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   420
      Left            =   3060
      MaxLength       =   2
      TabIndex        =   0
      Top             =   675
      Width           =   615
   End
   Begin VB.CommandButton cmdSalir 
      BackColor       =   &H00C0FFFF&
      Caption         =   "&Salir"
      CausesValidation=   0   'False
      Height          =   615
      Left            =   3060
      Picture         =   "frmEstadiMO.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   1800
      Width           =   1095
   End
   Begin VB.CommandButton cmdimprime 
      BackColor       =   &H00C0FFFF&
      Caption         =   "&Imprimir"
      CausesValidation=   0   'False
      Height          =   615
      Left            =   1500
      Picture         =   "frmEstadiMO.frx":014A
      Style           =   1  'Graphical
      TabIndex        =   2
      ToolTipText     =   "Imprimir"
      Top             =   1800
      Width           =   1095
   End
   Begin VB.TextBox txtAl 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   420
      Left            =   3060
      MaxLength       =   2
      TabIndex        =   1
      Top             =   1155
      Width           =   615
   End
   Begin VB.Label Label1 
      BackColor       =   &H00BF6624&
      Caption         =   "Año:"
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
      Height          =   255
      Left            =   1500
      TabIndex        =   7
      Top             =   195
      Width           =   825
   End
   Begin VB.Label Label2 
      BackColor       =   &H00BF6624&
      Caption         =   "De la Semana:"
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
      Height          =   255
      Left            =   1500
      TabIndex        =   5
      Top             =   720
      Width           =   1575
   End
   Begin VB.Label Label3 
      BackColor       =   &H00BF6624&
      Caption         =   "A  la  Semana:"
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
      Height          =   255
      Left            =   1500
      TabIndex        =   4
      Top             =   1200
      Width           =   1575
   End
End
Attribute VB_Name = "frmEstadiMO"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Clave, punto As String
Dim alta As Boolean
Dim book
Dim Pun As Integer

Private Sub cmdimprime_click()
    On Error GoTo error
    If Trim(txtDel) = "" Then MsgBox "No Capturó Semana Inicial", vbCritical: Exit Sub
    If txtAl = "" Or txtAl = " " Then MsgBox "No Capturó Semana Final", vbCritical: Exit Sub
    If Val(txtDel) > Val(txtAl) Then MsgBox "La semana inicial debe ser menor o igual que la semana final", vbCritical, "Mensaje": Exit Sub
    arEstadisticaSemanal.DataControl1.ConnectionString = de.cn
    arEstadisticaSemanal.DataControl1.Source = "select * from vwestadisticasemanal where anio_hist=" & txtAño & " and sem_hist between " & txtDel & " and " & txtAl & " order by sem_hist"
    arEstadisticaSemanal.Show
    
    
    
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub


Private Sub cmdSalir_Click()
    Unload Me
End Sub

Private Sub Form_Load()
txtAño.Text = Year(Date)
End Sub

Private Sub txtAño_KeyPress(KeyAscii As Integer)
Dim intNumero As Integer
    Select Case KeyAscii
        Case 8
            Exit Sub
        Case 13
        txtDel.SetFocus
        
        Case Is < Asc("0"), Is > Asc("9")
            MsgBox "El valor debe ser numerico", vbCritical, "Produccion"
            KeyAscii = 0
    End Select
End Sub

Private Sub txtDel_KeyPress(KeyAscii As Integer)
    Dim intNumero As Integer
    Select Case KeyAscii
        Case 8
            Exit Sub
        Case 13
        txtAl.SetFocus
        Case 27
            Unload Me
        Case Is < Asc("0"), Is > Asc("9")
            MsgBox "El valor debe ser numerico", vbCritical, "Produccion"
            KeyAscii = 0
    End Select
End Sub

Private Sub txtAl_KeyPress(KeyAscii As Integer)
    Dim intNumero As Integer
    Select Case KeyAscii
        Case 8
            Exit Sub
        Case 13
        cmdimprime.SetFocus
        Case 27
            Unload Me
        Case Is < Asc("0"), Is > Asc("9")
            MsgBox "El valor debe ser numerico", vbCritical, "Produccion"
            KeyAscii = 0
        
    End Select
End Sub


