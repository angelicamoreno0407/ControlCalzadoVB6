VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmVacaciones 
   BackColor       =   &H8000000D&
   Caption         =   "Vacaciones"
   ClientHeight    =   4440
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   4860
   LinkTopic       =   "Form1"
   ScaleHeight     =   4440
   ScaleWidth      =   4860
   StartUpPosition =   3  'Windows Default
   Begin VB.TextBox txtDias 
      Alignment       =   2  'Center
      Enabled         =   0   'False
      Height          =   390
      Left            =   300
      TabIndex        =   10
      Text            =   "7"
      Top             =   3825
      Width           =   1440
   End
   Begin VB.TextBox txtSemana 
      Enabled         =   0   'False
      Height          =   390
      Left            =   2325
      TabIndex        =   8
      Top             =   3000
      Width           =   1440
   End
   Begin VB.TextBox txtUltimoPeriodo 
      Enabled         =   0   'False
      Height          =   390
      Left            =   300
      TabIndex        =   6
      Top             =   3000
      Width           =   1440
   End
   Begin VB.CommandButton btnImprime 
      Caption         =   "Imprimir"
      Height          =   540
      Left            =   1275
      TabIndex        =   5
      Top             =   1650
      Width           =   2115
   End
   Begin VB.Frame Frame3 
      BackColor       =   &H00BF6624&
      Caption         =   "Fecha de Ingreso:"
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
      Height          =   915
      Left            =   300
      TabIndex        =   0
      Top             =   300
      Width           =   4140
      Begin MSComCtl2.DTPicker dtpDel 
         Height          =   315
         Left            =   600
         TabIndex        =   1
         Top             =   300
         Width           =   1440
         _ExtentX        =   2540
         _ExtentY        =   556
         _Version        =   393216
         Format          =   72024065
         CurrentDate     =   43539
      End
      Begin MSComCtl2.DTPicker dtpAl 
         Height          =   315
         Left            =   2475
         TabIndex        =   2
         Top             =   300
         Width           =   1440
         _ExtentX        =   2540
         _ExtentY        =   556
         _Version        =   393216
         Format          =   72024065
         CurrentDate     =   43539
      End
      Begin VB.Label Label3 
         BackStyle       =   0  'Transparent
         Caption         =   "al"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   2175
         TabIndex        =   4
         Top             =   375
         Width           =   240
      End
      Begin VB.Label Label2 
         BackStyle       =   0  'Transparent
         Caption         =   "del"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   225
         TabIndex        =   3
         Top             =   375
         Width           =   315
      End
   End
   Begin VB.Label Label5 
      BackStyle       =   0  'Transparent
      Caption         =   "Dias Laborables:"
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   300
      TabIndex        =   11
      Top             =   3525
      Width           =   1665
   End
   Begin VB.Label Label4 
      BackStyle       =   0  'Transparent
      Caption         =   "Ultima Semana Pagada:"
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   2325
      TabIndex        =   9
      Top             =   2700
      Width           =   1815
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Año:"
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   300
      TabIndex        =   7
      Top             =   2700
      Width           =   1665
   End
End
Attribute VB_Name = "frmVacaciones"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Command1_Click()

End Sub

Private Sub btnImprime_Click()
If (Year(dtpDel) <> Year(dtpAl)) Or dtpDel > dtpAl Then
    MsgBox "Los años de las fechas no coinciden. O bien la fecha inicial es menor a la final. CORRIJA !! ", vbCritical, "CCalzado"
    Exit Sub
End If
'Consulto las configuraciones

Dim rsConfig As ADODB.Recordset
Set rsConfig = New ADODB.Recordset
rsConfig.Open "Select conceptonomina,prima from configuraciones", de.cn, adOpenKeyset, adLockReadOnly
If rsConfig.RecordCount > 0 Then
    If IsNull(rsConfig!conceptonomina) Then
        MsgBox "Los parametros de Vacaciones no han sido configurados. Avise a su Administrador!!", vbCritical, "CCalzado"
        Exit Sub
    
    End If
Else
        MsgBox "Los parametros de Vacaciones no han sido configurados. Avise a su Administrador!!", vbCritical, "CCalzado"
        Exit Sub
End If
Dim pr
pr = rsConfig!prima / 100

Dim sql
sql = "set dateformat dmy SELECT *, " & _
            " DATEDIFF(year, Fingreso, '" & dtpAl & "') - CASE WHEN DATEADD(year, DATEDIFF(year, Fingreso, '" & dtpAl & "'), Fingreso) > '" & dtpAl & "' THEN 1 ELSE 0 END As AñosCumplidos, " & _
            " isnull((select per_hist from historico where emp_hist= vwfechaingvacacionesEmpleado.cveEmpleado and con_hist= " & rsConfig!conceptonomina & " and anio_hist= " & txtUltimoPeriodo & " and sem_hist=" & txtSemana & "),0) as UltimoSueldo, " & _
            " round(isnull((select per_hist from historico where emp_hist= vwfechaingvacacionesEmpleado.cveEmpleado and con_hist= " & rsConfig!conceptonomina & " and anio_hist= " & txtUltimoPeriodo & " and sem_hist=" & txtSemana & "),0)/ " & txtDias & ",2) as sueldoDiario, " & _
            " (select dias from vacacionesvigentes where (DATEDIFF(year, vwfechaingvacacionesEmpleado.Fingreso, '" & dtpAl & "') - CASE WHEN DATEADD(year, DATEDIFF(year, vwfechaingvacacionesEmpleado.Fingreso, '" & dtpAl & "'), vwfechaingvacacionesEmpleado.Fingreso) > '" & dtpAl & "' THEN 1 ELSE 0 END) between año1 and año2   ) as diasVacaciones, " & _
            " (round(isnull((select per_hist from historico where emp_hist= vwfechaingvacacionesEmpleado.cveEmpleado and con_hist= " & rsConfig!conceptonomina & " and anio_hist= " & txtUltimoPeriodo & " and sem_hist=" & txtSemana & "),0)/ " & txtDias & ",2)* (select dias from vacacionesvigentes where (DATEDIFF(year, vwfechaingvacacionesEmpleado.Fingreso, '" & dtpAl & "') - CASE WHEN DATEADD(year, DATEDIFF(year, vwfechaingvacacionesEmpleado.Fingreso, '" & dtpAl & "'), vwfechaingvacacionesEmpleado.Fingreso) > '" & dtpAl & "' THEN 1 ELSE 0 END) between año1 and año2   )) as MontoVacaciones, " & _
            " ((round(isnull((select per_hist from historico where emp_hist= vwfechaingvacacionesEmpleado.cveEmpleado and con_hist= " & rsConfig!conceptonomina & " and anio_hist= " & txtUltimoPeriodo & " and sem_hist=" & txtSemana & "),0)/ " & txtDias & ",2)* (select dias from vacacionesvigentes where (DATEDIFF(year, vwfechaingvacacionesEmpleado.Fingreso, '" & dtpAl & "') - CASE WHEN DATEADD(year, DATEDIFF(year, vwfechaingvacacionesEmpleado.Fingreso, '" & dtpAl & "'), vwfechaingvacacionesEmpleado.Fingreso) > '" & dtpAl & "' THEN 1 ELSE 0 END) between año1 and año2   ))) * " & pr & " as Prima, " & _
            " (round(isnull((select per_hist from historico where emp_hist= vwfechaingvacacionesEmpleado.cveEmpleado and con_hist= " & rsConfig!conceptonomina & " and anio_hist= " & txtUltimoPeriodo & " and sem_hist=" & txtSemana & "),0)/ " & txtDias & ",2)* (select dias from vacacionesvigentes where (DATEDIFF(year, vwfechaingvacacionesEmpleado.Fingreso, '" & dtpAl & "') - CASE WHEN DATEADD(year, DATEDIFF(year, vwfechaingvacacionesEmpleado.Fingreso, '" & dtpAl & "'), vwfechaingvacacionesEmpleado.Fingreso) > '" & dtpAl & "' THEN 1 ELSE 0 END) between año1 and año2   ))+ " & _
            "(((round(isnull((select per_hist from historico where emp_hist= vwfechaingvacacionesEmpleado.cveEmpleado and con_hist= " & rsConfig!conceptonomina & " and anio_hist= " & txtUltimoPeriodo & " and sem_hist=" & txtSemana & "),0)/ " & txtDias & ",2)* (select dias from vacacionesvigentes where (DATEDIFF(year, vwfechaingvacacionesEmpleado.Fingreso, '" & dtpAl & "') - CASE WHEN DATEADD(year, DATEDIFF(year, vwfechaingvacacionesEmpleado.Fingreso, '" & dtpAl & "'), vwfechaingvacacionesEmpleado.Fingreso) > '" & dtpAl & "' THEN 1 ELSE 0 END) between año1 and año2   ))) * " & pr & ") as Total " & _
            " From vwfechaingvacacionesEmpleado Where  DATEADD(year, DATEDIFF(year, fingreso, '" & dtpAl & "'), Fingreso) " & _
            " Between '" & dtpDel & "' AND '" & dtpAl & "'  and (DATEDIFF(year, Fingreso, '" & dtpAl & "') - CASE WHEN DATEADD(year, DATEDIFF(year, Fingreso, '" & dtpAl & "'), Fingreso) > '" & dtpAl & "' THEN 1 ELSE 0 END)>0 order by cveDepartamento,Empleado"
            
arVacaciones.DataControl1.ConnectionString = de.cn.ConnectionString
arVacaciones.DataControl1.CommandTimeout = 0
arVacaciones.DataControl1.Source = sql
arVacaciones.Label12 = Str(dtpDel) + " Al " + Str(dtpAl)
arVacaciones.Show
End Sub

Private Sub Form_Load()
dtpDel = Date
dtpAl = Date
txtUltimoPeriodo = Year(Date)
Semana

End Sub

Private Sub Semana()
Dim rs As ADODB.Recordset
Set rs = New ADODB.Recordset
rs.Open "Select max(sem_hist) as semana from historico where anio_hist = " & txtUltimoPeriodo & "", de.cn, adOpenKeyset, adLockReadOnly
If rs.RecordCount > 0 Then txtSemana = rs!Semana Else txtSemana = "0"
End Sub

Private Sub txtDias_KeyPress(KeyAscii As Integer)
Select Case KeyAscii
        Case 8
            Exit Sub
        Case 13
            btnImprime.SetFocus
            
        
        Case Is < Asc("0"), Is > Asc("9")
            MsgBox "El valor debe ser numerico", vbCritical, "conceptos"
            KeyAscii = 0
    End Select

End Sub

Private Sub txtUltimoPeriodo_KeyPress(KeyAscii As Integer)
Select Case KeyAscii
        Case 8
            Exit Sub
        Case 13
            Semana
            
        
        Case Is < Asc("0"), Is > Asc("9")
            MsgBox "El valor debe ser numerico", vbCritical, "conceptos"
            KeyAscii = 0
    End Select

End Sub
