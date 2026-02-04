VERSION 5.00
Begin VB.Form frmActualizaCostosdeConsumos 
   BackColor       =   &H00BF6624&
   Caption         =   "Actualizar costos de consumos"
   ClientHeight    =   2790
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   5760
   LinkTopic       =   "Form1"
   ScaleHeight     =   2790
   ScaleWidth      =   5760
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      BackColor       =   &H00BF6624&
      Caption         =   "Materiales"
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
      Height          =   1065
      Left            =   300
      TabIndex        =   2
      Top             =   1200
      Width           =   4890
      Begin VB.TextBox txtMaterial 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   2700
         TabIndex        =   5
         Top             =   300
         Visible         =   0   'False
         Width           =   1590
      End
      Begin VB.OptionButton optUnMat 
         BackColor       =   &H00BF6624&
         Caption         =   "Solo uno"
         ForeColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   1650
         TabIndex        =   4
         Top             =   300
         Width           =   990
      End
      Begin VB.OptionButton optTodosMat 
         BackColor       =   &H00BF6624&
         Caption         =   "Todos"
         ForeColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   225
         TabIndex        =   3
         Top             =   300
         Value           =   -1  'True
         Width           =   840
      End
      Begin VB.Label lblMaterial 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   150
         TabIndex        =   6
         Top             =   675
         Visible         =   0   'False
         Width           =   4515
      End
   End
   Begin VB.CommandButton btnProcesar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Procesar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1050
      Left            =   4200
      Picture         =   "frmActualizaCostosdeConsumos.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   75
      Width           =   945
   End
   Begin VB.CommandButton btnSalir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Salir"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   0
      Picture         =   "frmActualizaCostosdeConsumos.frx":0871
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   0
      Width           =   735
   End
End
Attribute VB_Name = "frmActualizaCostosdeConsumos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub btnProcesar_Click()
    On Error GoTo error
    
    Dim varTrans As Boolean
    varTrans = False
    
    Dim varFiltro As String
    
    Dim rs As adodb.Recordset
    Set rs = New adodb.Recordset
    
    
    ' valido que el usuario tenga permisos para actualizar los costos de los materiales en consumos
    'rs.Open "select * from usuarios where cveusuario = " & varUsuario, de.cn, adOpenKeyset, adLockReadOnly
    'If rs.RecordCount > 0 Then
    '    If rs!actualizacostosconsumos <> 1 Then
    '        MsgBox "Usuario sin permisos para actualizar los costos de consumos. Proceso cancelado", vbCritical, "Mensaje"
    '        Exit Sub
    '    End If
    'Else
    '    MsgBox "Error al validar los permisos del usuario. Proceso cancelado", vbCritical, "Mensaje"
    '    Exit Sub
    'End If
    'rs.Close
    
    ' valido los permisos
    varProceso = "Actualiza Costo de Consumos"
    frmContraseña.Show 1
    If varAutorizado <> "AUTORIZADO" Then MsgBox "Usuario sin permisos para este proceso. Proceso cancelado.", vbCritical, "Mensaje": de.cn.RollbackTrans: Exit Sub
    
    
    If optUnMat Then If Trim(txtMaterial) = "" Then MsgBox "Indique el material", vbCritical, "Mensaje": txtMaterial.SetFocus: Exit Sub
    
    If MsgBox("Confirme que desea actualizar el costo de los materiales en consumos", vbQuestion + vbYesNo + vbDefaultButton2, "¡¡    C O N F I R M A C I Ó N    !!!") = vbNo Then Exit Sub
    If MsgBox("Esto modificará el costo de los materiales en consumos, ¿ desea continuar  ? ", vbQuestion + vbYesNo + vbDefaultButton2, "¡¡    C O N F I R M A C I Ó N    !!!") = vbNo Then Exit Sub
    
    de.cn.BeginTrans
    varTrans = True
    
    varFiltro = " where cvematerial > 0"
    
    If optUnMat Then varFiltro = varFiltro & " and cvematerial = " & Val(txtMaterial)
    
    rs.Open "select * from materiales " & varFiltro, de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        rs.MoveFirst
        Do While Not rs.EOF
            de.cn.Execute "update consumosxpieza set precio = (" & rs!costoa / rs!equivalenciaucosteo & "), usuariomod = " & varUsuarioAutorizado & ", fechamod = '" & FechaYHoraServidor & "' where material = " & rs!cvematerial
            rs.MoveNext
        Loop
    Else
        MsgBox "No hay materiales por actualizar", vbExclamation, "Mensaje"
    End If
    
    de.cn.CommitTrans
    varTrans = False
    MsgBox "Datos actualizados correctamente", vbInformation, "Mensaje"
    Exit Sub
    
error:
    If varTrans Then de.cn.RollbackTrans
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnSalir_Click()
    Unload Me
End Sub

Private Sub optTodosMat_Click()
    txtMaterial.Visible = False
    lblMaterial.Visible = False
End Sub

Private Sub optUnMat_Click()
    txtMaterial.Visible = True
    lblMaterial.Visible = True
    txtMaterial = ""
    txtMaterial.SetFocus
End Sub

Private Sub txtMaterial_Change()
    lblMaterial = ""
End Sub

Private Sub txtMaterial_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If KeyAscii = 13 Then
        If Trim(txtMaterial) = "" Then
            varAyudaCatalogo = "Materiales"
            frmAyudaCatalogos.Show 1
            txtMaterial = varcveAyuda
        End If
        
        txtMaterial_Validate True
        btnProcesar.SetFocus
        Exit Sub
    End If
    
    ValidaSoloEntero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtMaterial_Validate(Cancel As Boolean)
    On Error GoTo error
    If Trim(txtMaterial) = "" Then Exit Sub
    
    Dim rs As adodb.Recordset
    Set rs = New adodb.Recordset
    
    rs.Open "select * from materiales where cvematerial = " & Val(txtMaterial), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtMaterial = rs!cvematerial
        lblMaterial = rs!material
    Else
        MsgBox "No existe material con la clave indicada", vbCritical, "Mensaje"
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub
