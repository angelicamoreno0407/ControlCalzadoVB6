VERSION 5.00
Begin VB.Form frmNominp01Especial 
   BackColor       =   &H00808000&
   Caption         =   "Cierre de Nómina Especial"
   ClientHeight    =   3045
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   5445
   LinkTopic       =   "Form1"
   ScaleHeight     =   3045
   ScaleWidth      =   5445
   StartUpPosition =   3  'Windows Default
   Begin VB.TextBox txtAnio 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   1050
      MaxLength       =   4
      TabIndex        =   6
      Top             =   1350
      Width           =   870
   End
   Begin VB.TextBox txtsem_hist 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   4350
      MaxLength       =   2
      TabIndex        =   0
      Top             =   1350
      Width           =   495
   End
   Begin VB.CommandButton cmdSalir 
      BackColor       =   &H00C0E0FF&
      Caption         =   "&Salir"
      CausesValidation=   0   'False
      Height          =   615
      Left            =   3480
      Picture         =   "frmNominp01Especial.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   2040
      Width           =   1095
   End
   Begin VB.CommandButton cmdContinuar 
      BackColor       =   &H00C0E0FF&
      Caption         =   "&Continuar"
      Height          =   615
      Left            =   1080
      Picture         =   "frmNominp01Especial.frx":014A
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   2040
      Width           =   975
   End
   Begin VB.Label Label4 
      BackStyle       =   0  'Transparent
      Caption         =   "Año:"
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
      Left            =   300
      TabIndex        =   7
      Top             =   1500
      Width           =   600
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "Semana a Cerrar:"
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
      Left            =   2100
      TabIndex        =   5
      Top             =   1440
      Width           =   2175
   End
   Begin VB.Label Label1 
      BackColor       =   &H00C0E0FF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Este Proceso mueve la nómina ESPECIAL a un archivo historico y elimina los conceptos de nomina ESPECIAL"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   855
      Left            =   0
      TabIndex        =   4
      Top             =   360
      Width           =   5415
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "¡ PRECAUCION !"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   1680
      TabIndex        =   3
      Top             =   0
      Width           =   2415
   End
End
Attribute VB_Name = "frmNominp01Especial"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim rsNomina As ADODB.Recordset
Dim rsHistorico As ADODB.Recordset
Dim rsPrestamos As ADODB.Recordset
Dim rsvales As ADODB.Recordset
Dim rsValesHistorico As ADODB.Recordset

Dim Campos, m
Dim wlote As Double
Dim Fecha As Date
Dim Mensaje

Private Sub cmdContinuar_Click()
    On Error GoTo error
    
    Dim sem, Emp, Con, per, ded As Double

    
    de.cn.BeginTrans
    
    rsNomina.Requery
    rsHistorico.Requery
    
    If rsHistorico.RecordCount > 0 Then rsHistorico.MoveFirst
    If rsNomina.RecordCount > 0 Then
        rsHistorico.Filter = "sem_hist = " & txtsem_hist.Text & " and anio_hist = " & txtAnio.Text & ""
        If rsHistorico.EOF = False Then
            MsgBox "ESTA SEMANA YA FUE CERRADA", vbCritical, "CIERRE"
            rsHistorico.MoveFirst
            txtsem_hist.SetFocus
            de.cn.RollbackTrans
            Exit Sub
        End If
     
        With rsNomina
            .MoveFirst
            sem = txtsem_hist
            Do While Not .EOF
                Campos = txtAnio & ", " & sem & "," & !emp_nom & "," & !con_nom & "," & !per_nom & "," & !ded_nom & ", getdate(), " & !orden
                de.cn.Execute "Insert into historicoESPECIAL Values (" & Campos & ")"
                .MoveNext
            Loop
        End With
        
        de.cn.Execute "delete FROM NOMINAESPECIAL"
        
    End If
  
    ' 2016/10/08  Isra.  Borro los registros de la tabla de prestaos que estén en cero
    
    
    de.cn.CommitTrans
    MsgBox "CIERRE ESPECIAL TERMINADO", vbInformation, "Mensaje"
    Unload frmNominp01Especial
    
    Exit Sub
    
error:
    de.cn.RollbackTrans
    MsgBox "No se Realizó el cierre, Inténtelo nuevamente:  " & Err.Description & "  infórmelo a su área de sistemas", vbCritical, "Mensaje"

 
End Sub

Private Sub cmdSalir_Click()
Unload Me
End Sub

Private Sub Form_Load()
    Set rsNomina = New ADODB.Recordset
    rsNomina.Open "select n.*, c.orden from nominaESPECIAL n inner join conceptos c on n.con_nom = c.num_con order by emp_nom", de.cn, adOpenKeyset, adLockReadOnly
    Set rsHistorico = New ADODB.Recordset
    rsHistorico.Open "select * from historicoESPECIAL order by sem_hist,emp_hist,con_hist", de.cn, adOpenKeyset, adLockPessimistic
    Set rsPrestamos = New ADODB.Recordset
        'Set rsValesHistorico = New ADODB.Recordset
    'rsValesHistorico.Open "select * from valeshistorico order by Emp_vale, sem_vale", de.cn, adOpenKeyset, adLockPessimistic
    txtAnio = FuncionesGlobales.AñoServidor
    txtAnio.Enabled = False
End Sub

Private Sub txtSem_Hist_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
       KeyAscii = 0
       cmdContinuar.SetFocus
    Else
        If KeyAscii = vbKeyEscape Then
           KeyAscii = 0
           Unload frmNominp01
        Else
           If KeyAscii = 8 Then
              Exit Sub
           Else
              If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then
                 MsgBox "El valor debe ser numerico", vbCritical, "CIERRE"
                 KeyAscii = 0
              End If
           End If
        End If
    End If
End Sub
