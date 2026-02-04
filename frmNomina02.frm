VERSION 5.00
Begin VB.Form frmNomina02 
   BackColor       =   &H8000000D&
   Caption         =   "Altas,Bajas y Cambios de Departamentos"
   ClientHeight    =   3195
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   5235
   LinkTopic       =   "Form1"
   ScaleHeight     =   3195
   ScaleWidth      =   5235
   StartUpPosition =   3  'Windows Default
   Begin VB.TextBox txtCor_Dep 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   2400
      MaxLength       =   5
      TabIndex        =   13
      Top             =   1560
      Width           =   1335
   End
   Begin VB.TextBox txtNum_Dep 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   1800
      MaxLength       =   2
      TabIndex        =   0
      Top             =   255
      Width           =   495
   End
   Begin VB.TextBox txtDes_Dep 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   1800
      MaxLength       =   20
      TabIndex        =   1
      Top             =   840
      Width           =   2655
   End
   Begin VB.CommandButton cmdPrevio 
      BackColor       =   &H00C0FFFF&
      Caption         =   "&RePg"
      CausesValidation=   0   'False
      BeginProperty Font 
         Name            =   "MS Serif"
         Size            =   6.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   240
      Picture         =   "frmNomina02.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   2295
      Width           =   495
   End
   Begin VB.CommandButton cmdProximo 
      BackColor       =   &H00C0FFFF&
      Caption         =   "&AvPg"
      CausesValidation=   0   'False
      BeginProperty Font 
         Name            =   "MS Serif"
         Size            =   6.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   960
      Picture         =   "frmNomina02.frx":0442
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   2295
      Width           =   495
   End
   Begin VB.CommandButton cmdBusca 
      BackColor       =   &H00C0FFFF&
      Caption         =   "F&5"
      CausesValidation=   0   'False
      Height          =   615
      Left            =   1695
      Picture         =   "frmNomina02.frx":0884
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   2280
      Width           =   495
   End
   Begin VB.CommandButton cmdGraba 
      BackColor       =   &H00C0FFFF&
      Caption         =   "F&10"
      CausesValidation=   0   'False
      Height          =   615
      Left            =   2415
      Picture         =   "frmNomina02.frx":0CC6
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   2295
      Width           =   495
   End
   Begin VB.CommandButton cmdSalir 
      BackColor       =   &H00C0FFFF&
      Caption         =   "&Salir"
      CausesValidation=   0   'False
      Height          =   615
      Left            =   4575
      Picture         =   "frmNomina02.frx":1108
      Style           =   1  'Graphical
      TabIndex        =   8
      Top             =   2295
      Width           =   495
   End
   Begin VB.CommandButton cmdborra 
      BackColor       =   &H00C0FFFF&
      Caption         =   "F&8"
      Height          =   615
      Left            =   3135
      Picture         =   "frmNomina02.frx":1252
      Style           =   1  'Graphical
      TabIndex        =   6
      Top             =   2295
      Width           =   495
   End
   Begin VB.CommandButton cmdimprime 
      BackColor       =   &H00C0FFFF&
      Caption         =   "F&4"
      CausesValidation=   0   'False
      Height          =   615
      Left            =   3855
      Picture         =   "frmNomina02.frx":155C
      Style           =   1  'Graphical
      TabIndex        =   7
      ToolTipText     =   "Imprimir"
      Top             =   2295
      Width           =   495
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Descripción Corta:"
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
      Height          =   375
      Left            =   120
      TabIndex        =   12
      Top             =   1560
      Width           =   2295
   End
   Begin VB.Label lblNum_Dep 
      BackStyle       =   0  'Transparent
      Caption         =   "Número.......:"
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
      Left            =   120
      TabIndex        =   11
      Top             =   360
      Width           =   1455
   End
   Begin VB.Label lblDes_Dep 
      BackStyle       =   0  'Transparent
      Caption         =   "Descripción:"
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
      Height          =   375
      Left            =   120
      TabIndex        =   10
      Top             =   960
      Width           =   1575
   End
   Begin VB.Label lblIndica 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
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
      Height          =   495
      Left            =   3120
      TabIndex        =   9
      Top             =   120
      Width           =   1575
   End
End
Attribute VB_Name = "frmNomina02"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' Todas las Variables deben declararse
Option Explicit
Dim Clave As String
Dim alta As Boolean
Dim book
Dim rsDeptos As ADODB.Recordset

Private Sub cmdborra_Click()
    On Error GoTo error
    If lblIndica.Caption = "MODIFICAR" Then
       rsDeptos.Delete
       LimpiaP
    End If
    
    lblIndica.Caption = " "
    rsDeptos.Requery
    If rsDeptos.RecordCount > 0 Then
        If book > 1 Then
           book = book - 1
        Else
           book = "X"
        End If
    End If
    txtNum_Dep.SetFocus
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub



Private Sub cmdGraba_Click()
    On Error GoTo error
    Dim Clave As String
    Dim Campos As String
        If txtDes_Dep = "" Then txtDes_Dep = " "
        If txtCor_Dep = "" Then txtCor_Dep = " "
    If alta Then
        Campos = "" & txtNum_Dep & ",'" & txtDes_Dep & "','" & txtCor_Dep & "'"
        De.cn2.Execute "Insert into departamentos Values (" & Campos & ")"
    Else
        With rsDeptos
            !des_dep = txtDes_Dep
            !cor_dep = txtCor_Dep
        End With
        rsDeptos.Update
    End If
    lblIndica.Caption = " "
    rsDeptos.Requery
    LimpiaP
    txtNum_Dep.SetFocus
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub cmdimprime_click()
    On Error GoTo error
    'De.rscmDepartamentos.Requery
    If De.rscmDepartamentos.State = 1 Then De.rscmDepartamentos.Close
    De.rscmDepartamentos.Open
    
    drNomina02.Show
    txtNum_Dep.SetFocus
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub cmdPrevio_Click()
    On Error GoTo error
    With rsDeptos
        If .RecordCount > 0 Then
        If book <> "X" Then .Bookmark = book
            .MovePrevious
            If .BOF Then .MoveFirst
            txtNum_Dep = !num_dep
            txtnum_dep_Validate True
        End If
    End With
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub cmdProximo_Click()
    On Error GoTo error
    With rsDeptos
        If .RecordCount > 0 Then
            If book <> "X" Then
                .Bookmark = book
                .MoveNext
            Else
                .MoveFirst
            End If
            If .EOF Then .MoveLast
            txtNum_Dep = !num_dep
            txtnum_dep_Validate True
        End If
    End With
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub cmdSalir_Click()
   Unload frmNomina02
End Sub

Private Sub Form_Load()
    On Error GoTo error
    
    Set rsDeptos = New ADODB.Recordset
    rsDeptos.Open "select * from departamentos order by num_dep", De.cn2, adOpenKeyset, adLockPessimistic
    txtNum_Dep.ForeColor = RGB(0, 100, 200)
    txtNum_Dep.Text = ""
    book = "X"
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Public Sub LimpiaP()
    txtNum_Dep.Enabled = True
    lblIndica.Caption = ""
    LimpiaText
    txtNum_Dep.SetFocus
End Sub

Private Sub txtnum_dep_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 116 Then
       KeyCode = 0
       SendKeys "%{5}", True
    End If
    If KeyCode = 9 Then
       KeyCode = 0
       SendKeys "%{5}", True
    End If
       If KeyCode = 33 Then
       KeyCode = 0
       SendKeys "%{R}", True
    End If
    If KeyCode = 34 Then
       KeyCode = 0
       SendKeys "%{A}", True
    End If
    If KeyCode = 115 Then
       KeyCode = 0
       SendKeys "%{4}", True
    End If
End Sub

Private Sub txtnum_dep_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    Dim intNumero As Integer
    Select Case KeyAscii
        Case 8
            Exit Sub
        Case 13
            txtnum_dep_Validate True
        Case 27
            Unload Me
        Case Is < Asc("0"), Is > Asc("9")
            MsgBox "El valor debe ser numerico", vbCritical, "Departamentos"
            KeyAscii = 0
    End Select
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtdes_dep_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 40 Then
       KeyCode = 0
       txtDes_Dep.SetFocus
    End If
    If KeyCode = 38 Then
       KeyCode = 0
       txtDes_Dep.SetFocus
    End If
    If KeyCode = 119 Then
       KeyCode = 0
       SendKeys "%{8}", True
    End If
    If KeyCode = 121 Then
       KeyCode = 0
       SendKeys "%{1}", True
    End If
    If KeyCode = 33 Then
       KeyCode = 0
       SendKeys "%{R}", True
    End If
    If KeyCode = 34 Then
       KeyCode = 0
       SendKeys "%{A}", True
    End If
    If KeyCode = 115 Then
       KeyCode = 0
       SendKeys "%{4}", True
    End If
End Sub

Private Sub txtdes_dep_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
       KeyAscii = 0
       txtDes_Dep.SetFocus
    End If
    If KeyAscii = vbKeyEscape Then
       KeyAscii = 0
       LimpiaP
    End If
End Sub

Private Sub txtnum_dep_Validate(Cancel As Boolean)
    On Error GoTo error
    Dim Clave As Integer
    If txtNum_Dep = "" Then
        Cancel = True
        Exit Sub
    End If
    Clave = txtNum_Dep
    With rsDeptos
         If .RecordCount > 0 Then
            .MoveFirst
            .Find "num_dep= '" & txtNum_Dep & "'"
         End If
        If .EOF Then
            Captura frmProduc05
            txtNum_Dep = Clave
            txtDes_Dep.SetFocus
            alta = True
            lblIndica.Caption = "ALTA"
            book = "X"
        Else
            MostrarDatos
            alta = False
            lblIndica.Caption = "MODIFICAR"
            book = .Bookmark
        End If
    End With
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtDes_dep_LostFocus()
    txtDes_Dep.ForeColor = RGB(0, 0, 0)
End Sub

Public Sub LimpiaText()
    txtDes_Dep = ""
    txtCor_Dep = ""
End Sub

Private Sub MostrarDatos()
    With rsDeptos
        txtDes_Dep = !des_dep
        txtCor_Dep = !cor_dep
    End With
    txtDes_Dep.SetFocus
End Sub

