VERSION 5.00
Begin VB.Form frmNomina04 
   BackColor       =   &H8000000D&
   ClientHeight    =   8460
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   7335
   LinkTopic       =   "Form1"
   ScaleHeight     =   8460
   ScaleWidth      =   7335
   StartUpPosition =   3  'Windows Default
   Begin VB.CheckBox chkCandado 
      BackColor       =   &H8000000D&
      Height          =   390
      Left            =   2850
      TabIndex        =   35
      Top             =   5175
      Width           =   240
   End
   Begin VB.CheckBox chkEstadistica 
      BackColor       =   &H8000000D&
      Height          =   390
      Left            =   2850
      TabIndex        =   33
      Top             =   5850
      Width           =   240
   End
   Begin VB.CheckBox chkAhorro 
      BackColor       =   &H8000000D&
      Height          =   465
      Left            =   5025
      TabIndex        =   31
      Top             =   1650
      Width           =   240
   End
   Begin VB.CheckBox chkFiscal 
      BackColor       =   &H8000000D&
      Height          =   465
      Left            =   1920
      TabIndex        =   29
      Top             =   4320
      Width           =   240
   End
   Begin VB.CheckBox chkInt 
      BackColor       =   &H8000000D&
      Height          =   465
      Left            =   1950
      TabIndex        =   27
      Top             =   3150
      Width           =   240
   End
   Begin VB.TextBox txtConInt 
      Alignment       =   2  'Center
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
      Left            =   5475
      MaxLength       =   2
      TabIndex        =   25
      Top             =   3825
      Width           =   1470
   End
   Begin VB.CheckBox chkInteres 
      BackColor       =   &H8000000D&
      Height          =   465
      Left            =   1950
      TabIndex        =   22
      Top             =   3750
      Width           =   240
   End
   Begin VB.CommandButton btnNuevo 
      BackColor       =   &H00C0FFFF&
      Caption         =   "&Nuevo"
      Height          =   660
      Left            =   75
      Picture         =   "frmNomina04.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   21
      Top             =   6825
      Width           =   585
   End
   Begin VB.OptionButton optDeduccion 
      BackColor       =   &H8000000D&
      Caption         =   "Deducción"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000E&
      Height          =   390
      Left            =   2025
      TabIndex        =   20
      Top             =   120
      Width           =   1665
   End
   Begin VB.OptionButton optPercepcion 
      BackColor       =   &H8000000D&
      Caption         =   "Percepción"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000E&
      Height          =   390
      Left            =   225
      TabIndex        =   19
      Top             =   150
      Value           =   -1  'True
      Width           =   1515
   End
   Begin VB.CommandButton Command1 
      BackColor       =   &H0080C0FF&
      Caption         =   "Ordenar Conceptos"
      Height          =   615
      Left            =   5925
      Style           =   1  'Graphical
      TabIndex        =   18
      Top             =   6900
      Width           =   1290
   End
   Begin VB.CheckBox chkHabilitado 
      BackColor       =   &H8000000D&
      Height          =   465
      Left            =   1950
      TabIndex        =   17
      Top             =   2100
      Width           =   240
   End
   Begin VB.CheckBox chkReservado 
      BackColor       =   &H8000000D&
      Height          =   465
      Left            =   1950
      TabIndex        =   14
      Top             =   1650
      Width           =   240
   End
   Begin VB.CheckBox chkFijo 
      BackColor       =   &H8000000D&
      Height          =   465
      Left            =   1950
      TabIndex        =   12
      Top             =   2625
      Width           =   240
   End
   Begin VB.TextBox txtNum_Con 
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
      Left            =   1875
      MaxLength       =   5
      TabIndex        =   0
      Top             =   585
      Width           =   1170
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
      Left            =   915
      Picture         =   "frmNomina04.frx":0509
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   6885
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
      Left            =   1635
      Picture         =   "frmNomina04.frx":094B
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   6885
      Width           =   495
   End
   Begin VB.CommandButton cmdBusca 
      BackColor       =   &H00C0FFFF&
      Caption         =   "F&5"
      CausesValidation=   0   'False
      Height          =   615
      Left            =   2355
      Picture         =   "frmNomina04.frx":0D8D
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   6870
      Width           =   495
   End
   Begin VB.CommandButton cmdGraba 
      BackColor       =   &H00C0FFFF&
      Caption         =   "F&10"
      CausesValidation=   0   'False
      Height          =   615
      Left            =   3090
      Picture         =   "frmNomina04.frx":11CF
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   6885
      Width           =   495
   End
   Begin VB.CommandButton cmdSalir 
      BackColor       =   &H00C0FFFF&
      Caption         =   "&Salir"
      CausesValidation=   0   'False
      Height          =   615
      Left            =   5250
      Picture         =   "frmNomina04.frx":1611
      Style           =   1  'Graphical
      TabIndex        =   8
      Top             =   6885
      Width           =   495
   End
   Begin VB.CommandButton cmdborra 
      BackColor       =   &H00C0FFFF&
      Caption         =   "F&8"
      Height          =   615
      Left            =   3810
      Picture         =   "frmNomina04.frx":175B
      Style           =   1  'Graphical
      TabIndex        =   6
      Top             =   6885
      Width           =   495
   End
   Begin VB.CommandButton cmdimprime 
      BackColor       =   &H00C0FFFF&
      Caption         =   "F&4"
      CausesValidation=   0   'False
      Height          =   615
      Left            =   4530
      Picture         =   "frmNomina04.frx":1A65
      Style           =   1  'Graphical
      TabIndex        =   7
      ToolTipText     =   "Imprimir"
      Top             =   6885
      Width           =   495
   End
   Begin VB.TextBox txtDes_Con 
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
      Left            =   1845
      MaxLength       =   50
      TabIndex        =   1
      Top             =   1290
      Width           =   2565
   End
   Begin VB.Label Label7 
      BackColor       =   &H8000000D&
      Caption         =   "Concepto con Candado en captura"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000E&
      Height          =   600
      Left            =   150
      TabIndex        =   36
      Top             =   4875
      Width           =   2640
   End
   Begin VB.Line Line2 
      BorderColor     =   &H80000000&
      X1              =   75
      X2              =   7275
      Y1              =   5775
      Y2              =   5775
   End
   Begin VB.Line Line1 
      X1              =   75
      X2              =   7275
      Y1              =   5700
      Y2              =   5700
   End
   Begin VB.Label Label6 
      BackColor       =   &H8000000D&
      Caption         =   "Estadistica Semanal"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000E&
      Height          =   300
      Left            =   150
      TabIndex        =   34
      Top             =   5925
      Width           =   2640
   End
   Begin VB.Label Label5 
      BackColor       =   &H8000000D&
      Caption         =   "Ahorro"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000E&
      Height          =   390
      Left            =   3225
      TabIndex        =   32
      Top             =   1725
      Width           =   1740
   End
   Begin VB.Label Label4 
      BackColor       =   &H8000000D&
      Caption         =   "Recibo Fiscal"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000E&
      Height          =   300
      Left            =   120
      TabIndex        =   30
      Top             =   4440
      Width           =   1740
   End
   Begin VB.Label lblInt 
      BackColor       =   &H8000000D&
      Caption         =   "Usar como interés"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000E&
      Height          =   540
      Left            =   150
      TabIndex        =   28
      Top             =   3150
      Width           =   1740
   End
   Begin VB.Label lblDesInt 
      Alignment       =   2  'Center
      BackColor       =   &H8000000D&
      Caption         =   " "
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000E&
      Height          =   390
      Left            =   2625
      TabIndex        =   26
      Top             =   4350
      Width           =   4365
   End
   Begin VB.Label lblConInt 
      BackColor       =   &H8000000D&
      Caption         =   "Concepto de interes:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000E&
      Height          =   390
      Left            =   2775
      TabIndex        =   24
      Top             =   3825
      Width           =   2640
   End
   Begin VB.Label lblInteres 
      BackColor       =   &H8000000D&
      Caption         =   "Prestación con interés"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000E&
      Height          =   540
      Left            =   150
      TabIndex        =   23
      Top             =   3750
      Width           =   1740
   End
   Begin VB.Label Label3 
      BackColor       =   &H8000000D&
      Caption         =   "Habilitado"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000E&
      Height          =   390
      Left            =   150
      TabIndex        =   16
      Top             =   2175
      Width           =   1740
   End
   Begin VB.Label Label2 
      BackColor       =   &H8000000D&
      Caption         =   "Prestación"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000E&
      Height          =   390
      Left            =   150
      TabIndex        =   15
      Top             =   1725
      Width           =   1740
   End
   Begin VB.Label Label1 
      BackColor       =   &H8000000D&
      Caption         =   "Concepto Fijo"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000E&
      Height          =   390
      Left            =   150
      TabIndex        =   13
      Top             =   2700
      Width           =   1740
   End
   Begin VB.Label lblNum_Pue 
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
      Left            =   195
      TabIndex        =   11
      Top             =   690
      Width           =   1455
   End
   Begin VB.Label lblDes_Pue 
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
      Left            =   195
      TabIndex        =   10
      Top             =   1290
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
      Left            =   4275
      TabIndex        =   9
      Top             =   75
      Width           =   1575
   End
End
Attribute VB_Name = "frmNomina04"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' Todas las Variables deben declararse
Option Explicit
Dim Clave As String
Dim alta As Boolean
Dim book
Dim rsConceptos As ADODB.Recordset
Dim verificaRecibos As ADODB.Recordset

Private Sub btnNuevo_Click()
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    If optPercepcion Then
        rs.Open "Select Isnull(MAX(num_con), 0) + 1 as folio from conceptos where efecto = 'P'", de.cn, adOpenDynamic
        txtNum_Con = rs!folio
        txtNum_Con_Validate True
    Else
        rs.Open "Select isnull(MAX(num_con), 0) + 1 as folio from conceptos where efecto = 'D'", de.cn, adOpenDynamic
        If rs!folio = 1 Then txtNum_Con = 50 Else txtNum_Con = rs!folio
        txtNum_Con_Validate True
    End If
End Sub



Private Sub chkAhorro_Click()
chkReservado = 0
chkInteres = 0
chkInt = 0
End Sub

Private Sub chkFijo_Click()
    If chkReservado.Value = 1 Then MsgBox "Los conceptos para prestaciones no pueden ser fijos." & vbCrLf & vbCrLf & "Ya que se deduce automaticamente hasta que el empleado salde su deuda": chkFijo.Value = 0
End Sub

Private Sub chkInt_Click()
    chkAhorro = 0
    If chkInt.Value = 1 Then
        lblInteres.Enabled = False
        chkInteres.Enabled = False
    Else
        lblInteres.Enabled = True
        chkInteres.Enabled = True
    End If
End Sub

Private Sub chkInteres_Click()
    chkAhorro = 0
    If chkInteres.Value = 1 Then
        lblConInt.Enabled = True
        txtConInt.Enabled = True
        lblDesInt.Enabled = True
    Else
        lblConInt.Enabled = False
        txtConInt.Enabled = False
        lblDesInt.Enabled = False
    End If
End Sub

Private Sub chkReservado_Click()
    If chkReservado.Value = 1 Then
        If lblIndica = "ALTA" Then chkInteres.Value = 0
        chkFijo.Value = 0
        chkFijo.Enabled = False
        Label1.Enabled = False
        lblInt.Enabled = True
        chkInt.Enabled = True
        chkInt = 0
        lblInteres.Enabled = True
        chkInteres.Enabled = True
        chkInteres = 0
        chkAhorro = 0
    Else
        chkFijo.Enabled = True
        Label1.Enabled = True
        lblInt.Enabled = False
        chkInt.Enabled = False
        chkInt = 0
        lblConInt.Enabled = False
        txtConInt.Enabled = False
        lblDesInt.Enabled = False
        lblInteres.Enabled = False
        chkInteres.Enabled = False
        chkInteres = 0
        chkAhorro = 0
    End If
End Sub

Private Sub cmdBorra_Click()
    On Error GoTo error
    
    'PRIMERO TENGO QUE CHECAR QUE EL CONCEPTO NO SE ESTE USANDO EN NOMINA NI EN EL HISTORICO
        Dim rsBus As ADODB.Recordset
        Set rsBus = New ADODB.Recordset
        rsBus.Open "Select * from nomina where con_nom= " & txtNum_Con, de.cn, adOpenKeyset, adLockReadOnly
        If rsBus.RecordCount > 0 Then
            MsgBox "El concepto ya se esta utilizando en la nomina. No puede BORRARSE. PROCESO CANCELADO"
            Exit Sub
        End If
        Set rsBus = New ADODB.Recordset
        rsBus.Open "Select * from HISTORICO where con_HIST= " & txtNum_Con, de.cn, adOpenKeyset, adLockReadOnly
        If rsBus.RecordCount > 0 Then
            MsgBox "El concepto ya se esta utilizando en EL HISTORICO DE NOMINA. No puede BORRARSE. PROCESO CANCELADO"
            Exit Sub
        End If
        Set rsBus = New ADODB.Recordset
        rsBus.Open "Select * from NOMINAESPECIAL where con_nom= " & txtNum_Con, de.cn, adOpenKeyset, adLockReadOnly
        If rsBus.RecordCount > 0 Then
            MsgBox "El concepto ya se esta utilizando en la nomina ESPECIAL. No puede BORRARSE. PROCESO CANCELADO"
            Exit Sub
        End If
    
    
    
    If lblIndica.Caption = "MODIFICAR" Then
       rsConceptos.Delete
       LimpiaP
    End If
      lblIndica.Caption = " "
      rsConceptos.Requery
      If rsConceptos.RecordCount > 0 Then
         If book > 1 Then
            book = book - 1
         Else
            book = "X"
         End If
      End If
      txtNum_Con.SetFocus
      Exit Sub
   
error:
   MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub cmdGraba_Click()
    'On Error GoTo Error
    Dim Clave As String
    Dim Campos As String
    Dim Valor As String
    Dim rsOrden As ADODB.Recordset
    Dim interes As Integer
    Dim ConInt As Integer
    Dim valfis
    If chkAhorro Then
        Dim busahorro As ADODB.Recordset
        Set busahorro = New ADODB.Recordset
        busahorro.Open "Select * from conceptos where ahorro=1", de.cn, adOpenKeyset, adLockPessimistic
        If busahorro.RecordCount = 1 Then
            MsgBox "Ya existe un concepto marcado como ahorro. No podrá continuar", vbInformation, "Nominas"
            Exit Sub
        End If
        
    End If
    If chkFiscal.Visible Then
        valfis = chkFiscal.Value
    Else
        valfis = 0
    End If
    
    Set rsOrden = New ADODB.Recordset
    If chkInteres.Value = 1 And Trim(txtConInt) = "" Then
        MsgBox "La prestacion requiere un interes del catalogo de conceptos", vbCritical, "Error"
        Exit Sub
    End If
    'CADA CONCEPTO CON INERES DEBE LLEVAR SU PROPIO CONCEPTO DE INTERES, POR LO QUE
    'DEBO CHECAR QUE NO ESTE EN OTRO CONCEPOT
    If Trim(txtConInt) <> "" And Trim(txtConInt) <> "0" Then
        Dim RSCI As ADODB.Recordset
        Set RSCI = New ADODB.Recordset
        RSCI.Open "SELECT * FROM CONCEPTOS WHERE CONINT=" & txtConInt & " AND NUM_CON<> " & txtNum_Con & "", de.cn, adOpenKeyset, adLockReadOnly
        If RSCI.RecordCount > 0 Then
            MsgBox "EL CONCEPTO DE INTERES YA ESTA ASIGNADO A OTRO CONCEPTO DE PRESTACION. REVISE!!"
            RSCI.Close
            Exit Sub
        End If
        RSCI.Close
    End If
    rsOrden.Open "Select isnull(MAX(Orden), 0) + 1 as ultimo from conceptos", de.cn, adOpenStatic, adLockReadOnly
    If txtDes_Con = "" Then txtDes_Con = " "
    If alta Then
        If permAltaConceptosNomina <> 1 Then
            MsgBox "Usuario sin permiso para agregar conceptos de nomina", vbInformation, "CCalzado"
            Exit Sub
        End If
        If chkReservado.Value = 1 Then
            interes = chkInteres.Value
            If interes = 1 Then ConInt = txtConInt Else ConInt = 0
        Else
            interes = 0
        End If
        If txtNum_Con.Text >= 50 Then Valor = "D" Else Valor = "P"
        Campos = "" & txtNum_Con & ",'" & txtDes_Con & "', " & chkFijo.Value & ", " & chkReservado.Value & ", '" & Valor & "', " & chkHabilitado.Value & ", " & interes & ", " & ConInt & ", " & rsOrden!Ultimo & ", " & chkInt.Value & ", " & valfis & "," & chkAhorro & "," & chkEstadistica & "," & chkCandado & ""
        de.cn.Execute "Insert into conceptos Values (" & Campos & ")"
    Else
        Dim rsHist As ADODB.Recordset
        'PRIMERO TENGO QUE CHECAR QUE EL CONCEPTO NO SE ESTE USANDO EN NOMINA NI EN EL HISTORICO
        Dim rsBus As ADODB.Recordset
        Set rsBus = New ADODB.Recordset
        rsBus.Open "Select * from nomina where con_nom= " & txtNum_Con, de.cn, adOpenKeyset, adLockReadOnly
        If rsBus.RecordCount > 0 Then
            MsgBox "El concepto ya se esta utilizando en la nomina. No puede ser Modificado. Solo se actualizara estadistica semanal. Y el candado solo si tiene el permiso. "
            If permAltaConceptosNomina <> 1 Then
                de.cn.Execute "update conceptos set estadistica= " & chkEstadistica & " where num_con=" & txtNum_Con & ""
            Else
                de.cn.Execute "update conceptos set estadistica= " & chkEstadistica & ",candado=" & chkCandado & "  where num_con=" & txtNum_Con & ""
            End If
                
            Exit Sub
        End If
        Set rsBus = New ADODB.Recordset
        rsBus.Open "Select * from HISTORICO where con_HIST= " & txtNum_Con, de.cn, adOpenKeyset, adLockReadOnly
        If rsBus.RecordCount > 0 Then
            MsgBox "El concepto ya se esta utilizando en EL HISTORICO DE NOMINA. No puede ser Modificado. Solo se actualizara estadistica semanal"
            de.cn.Execute "update conceptos set estadistica= " & chkEstadistica & " where num_con=" & txtNum_Con & ""
            Exit Sub
        End If
        Set rsBus = New ADODB.Recordset
        rsBus.Open "Select * from NOMINAESPECIAL where con_nom= " & txtNum_Con, de.cn, adOpenKeyset, adLockReadOnly
        If rsBus.RecordCount > 0 Then
            MsgBox "El concepto ya se esta utilizando en la nomina ESPECIAL. No puede ser Modificado. PROCESO CANCELADO "
            Exit Sub
        End If
        With rsConceptos
            .MoveFirst
            .Find "num_con = " & txtNum_Con
            If txtNum_Con.Text >= 50 Then Valor = "D" Else Valor = "P"
            !fijo = chkFijo.Value
            !reservado = chkReservado.Value
            !habilitado = chkHabilitado.Value
            !fiscal = valfis
            !estadistica = chkEstadistica.Value
            
            If permAltaConceptosNomina = 1 Then
                !candado = chkCandado.Value
            End If
            
             !Des_Con = txtDes_Con
            If chkReservado.Value = 1 Then
                !interes = chkInteres.Value
                
                If chkInteres.Value = 1 Then !ConInt = txtConInt Else !ConInt = 0
            Else
                !interes = 0
            End If
            !esint = chkInt.Value
        End With
        
        
        rsConceptos.Update
    End If
    lblIndica.Caption = " "
    rsConceptos.Requery
    LimpiaP
    txtNum_Con.SetFocus
    Exit Sub
   
error:
   MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub cmdimprime_click()
    On Error GoTo error
    'De.rscmConceptos.Requery
    If de.rscmConceptos.State = 1 Then de.rscmConceptos.Close
    de.rscmConceptos.Open
    
    'drNomina04.Show
    txtNum_Con.SetFocus
    Exit Sub
   
error:
   MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub cmdPrevio_Click()
    On Error GoTo error
        If Val(txtNum_Con) = 1 Then Exit Sub
        txtNum_Con = Val(txtNum_Con) - 1
        txtNum_Con_Validate True
    Exit Sub
error:
   MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub cmdProximo_Click()
On Error GoTo error
            txtNum_Con = Val(txtNum_Con) + 1
            txtNum_Con_Validate True
        Exit Sub
error:
       MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub cmdSalir_Click()
   Unload frmNomina04
End Sub

Private Sub Command1_Click()
    frmOrdenaCon.Show 1
End Sub

Private Sub Form_Load()
    On Error GoTo error
    Set rsConceptos = New ADODB.Recordset
    rsConceptos.Open "select * from conceptos order by Num_Con", de.cn, adOpenKeyset, adLockPessimistic
    txtNum_Con.ForeColor = RGB(0, 100, 200)
    txtNum_Con.Text = ""
    book = "X"
    Set verificaRecibos = New ADODB.Recordset
    verificaRecibos.Open "Select * from generales", de.cn, adOpenKeyset, adLockPessimistic

    If verificaRecibos!recibosnominafiscales = 1 Then
        chkFiscal.Visible = True
        Label4.Visible = True
    Else
        chkFiscal.Visible = False
        Label4.Visible = False
    End If
    verificaRecibos.Close
    Exit Sub
error:
   MsgBox Err.Description, vbCritical, "Error"
End Sub

Public Sub LimpiaP()
    txtNum_Con.Enabled = True
    lblIndica.Caption = ""
    LimpiaText
    txtNum_Con.SetFocus
    chkHabilitado = 0
    chkReservado = 0
    chkFijo = 0
    chkInt = 0
    chkFiscal = 0
    chkAhorro = 0
    chkEstadistica = 0
    txtConInt = ""
    txtConInt.Enabled = False
    chkInteres.Enabled = False
    chkCandado = 0
    lblDesInt.Enabled = False
    lblConInt.Enabled = False
    'optPercepcion.Value = True
End Sub

Private Sub optDeduccion_Click()
    Label2.Enabled = True
    chkReservado.Enabled = True
    lblInt.Enabled = False
    chkInt.Enabled = False
    chkInteres.Enabled = False
    lblInteres.Enabled = False
    btnNuevo_Click
End Sub

Private Sub optPercepcion_Click()
    Label2.Enabled = False
    chkReservado.Enabled = False
    lblInteres.Enabled = False
    lblConInt.Enabled = False
    txtConInt.Enabled = False
    chkInteres.Enabled = False
    lblInt.Enabled = False
    chkInt.Enabled = False
    lblDesInt.Enabled = False
    chkInteres.Value = 0
    chkInt.Value = 0
    chkReservado.Value = 0
    btnNuevo_Click
End Sub

Private Sub txtConInt_Change()
    lblDesInt.Caption = ""
End Sub

Private Sub txtConInt_KeyPress(KeyAscii As Integer)
    ValidaSoloEntero KeyAscii
    If KeyAscii = 13 And Trim(txtConInt) = "" Then
        varAyudaCatalogo = "Interes"
        frmAyudaCatalogos.Show 1
        txtConInt = varcveAyuda
        lblDesInt = varDescAyuda
        Exit Sub
    End If
    If KeyAscii = 13 And Trim(txtConInt) <> "" Then
        txtConInt_Validate True
    End If
End Sub

Private Sub txtConInt_Validate(Cancel As Boolean)
Dim rsC As ADODB.Recordset
Set rsC = New ADODB.Recordset
If txtConInt = "" Then Exit Sub
rsC.Open "Select * from conceptos where num_con= " & txtConInt & "", de.cn, adOpenKeyset, adLockReadOnly
If rsC.RecordCount > 0 Then
    If rsC!reservado = 1 And rsC!esint = 1 Then
        lblDesInt = rsC!Des_Con
    Else
        MsgBox "Concepto no es interes", vbCritical, "Error"
        lblDesInt = ""
        txtConInt = ""
        
    End If
Else

    MsgBox "Concepto no existe", vbCritical, "Error"
    lblDesInt = ""
    txtConInt = ""
End If
End Sub

Private Sub txtNum_Con_Change()
    LimpiaP
End Sub

Private Sub txtNum_Con_KeyDown(KeyCode As Integer, Shift As Integer)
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

Private Sub txtNum_Con_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    Dim intNumero As Integer
    Select Case KeyAscii
        Case 8
            Exit Sub
        Case 13
            txtNum_Con_Validate True
        Case 27
            Unload Me
        Case Is < Asc("0"), Is > Asc("9")
            MsgBox "El valor debe ser numerico", vbCritical, "conceptos"
            KeyAscii = 0
    End Select
    Exit Sub
   
error:
   MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtDes_Con_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 40 Then
       KeyCode = 0
       txtDes_Con.SetFocus
    End If
    If KeyCode = 38 Then
       KeyCode = 0
       txtDes_Con.SetFocus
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

Private Sub txtDes_Con_KeyPress(KeyAscii As Integer)
    If KeyAscii = vbKeyReturn Then
       KeyAscii = 0
       txtDes_Con.SetFocus
    End If
    If KeyAscii = vbKeyEscape Then
       KeyAscii = 0
       LimpiaP
    End If
End Sub

Private Sub txtNum_Con_Validate(Cancel As Boolean)
    On Error GoTo error
    Dim Clave As Integer
    If Trim(txtNum_Con) = "" Then btnNuevo_Click
    Clave = txtNum_Con
    With rsConceptos
         .Filter = adFilterNone
         .Requery
         If .RecordCount > 0 Then
            .MoveFirst
            .Find "Num_Con= '" & txtNum_Con & "'"
         End If
        If .EOF Then
            'Captura frmProduc05
            txtNum_Con = Clave
            txtDes_Con.SetFocus
            alta = True
            lblIndica.Caption = "ALTA"
            chkHabilitado.Value = 1
            book = "X"
        Else
            MostrarDatos
            alta = False
            lblIndica.Caption = "MODIFICAR"
            book = .Bookmark
        End If
        If txtNum_Con < 50 Then
            optPercepcion = True
            lblInteres.Enabled = False
            chkInteres.Enabled = False
        Else
            optDeduccion = True
        End If
    End With
    Exit Sub
   
error:
   MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtDes_Con_LostFocus()
    txtDes_Con.ForeColor = RGB(0, 0, 0)
End Sub

Public Sub LimpiaText()
    txtDes_Con.Text = ""
    txtConInt = ""
    lblDesInt = ""
End Sub

Private Sub MostrarDatos()
    With rsConceptos
        txtDes_Con = !Des_Con
        chkFijo = !fijo
        chkReservado = !reservado
        chkHabilitado = !habilitado
        chkInteres = !interes
        txtConInt = !ConInt
        chkInt = !esint
        If chkFiscal.Visible Then
        chkFiscal = !fiscal
        End If
        If !ConInt <> 0 Then
            .MoveFirst
            .Find " num_con = " & txtConInt & ""
            lblDesInt = !Des_Con
        End If
        If IsNull(!ahorro) Then chkAhorro.Value = 0 Else chkAhorro.Value = !ahorro
        If IsNull(!estadistica) Then chkEstadistica.Value = 0 Else chkEstadistica.Value = !estadistica
        If IsNull(!candado) Then chkCandado.Value = 0 Else chkCandado.Value = !candado
    End With
    txtDes_Con.SetFocus
End Sub



