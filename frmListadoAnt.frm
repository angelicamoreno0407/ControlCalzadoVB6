VERSION 5.00
Begin VB.Form frmListadoAnt 
   BackColor       =   &H00BF6624&
   Caption         =   "Listados Anteriores"
   ClientHeight    =   5055
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   2865
   BeginProperty Font 
      Name            =   "MS Sans Serif"
      Size            =   8.25
      Charset         =   0
      Weight          =   700
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LinkTopic       =   "Form1"
   ScaleHeight     =   5055
   ScaleWidth      =   2865
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      Caption         =   "Tipo Nomina"
      Height          =   1365
      Left            =   75
      TabIndex        =   5
      Top             =   2025
      Width           =   2565
      Begin VB.OptionButton OptEspecial 
         Caption         =   "Especial"
         Height          =   390
         Left            =   300
         TabIndex        =   7
         Top             =   900
         Width           =   5040
      End
      Begin VB.OptionButton OptNormal 
         Caption         =   "Normal"
         Height          =   390
         Left            =   300
         TabIndex        =   6
         Top             =   300
         Value           =   -1  'True
         Width           =   4590
      End
   End
   Begin VB.CommandButton btnImprimir 
      BackColor       =   &H00C0FFFF&
      Caption         =   "Imprimir"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   1050
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   4050
      Width           =   1065
   End
   Begin VB.TextBox txtSemana 
      Alignment       =   2  'Center
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   1125
      TabIndex        =   1
      Top             =   1275
      Width           =   1440
   End
   Begin VB.TextBox txtAnio 
      Alignment       =   2  'Center
      Height          =   315
      Left            =   1125
      TabIndex        =   0
      Top             =   300
      Width           =   1440
   End
   Begin VB.Label Label2 
      BackColor       =   &H00BF6624&
      Caption         =   "Semana"
      ForeColor       =   &H8000000E&
      Height          =   315
      Left            =   375
      TabIndex        =   3
      Top             =   1275
      Width           =   690
   End
   Begin VB.Label Label1 
      BackColor       =   &H00BF6624&
      Caption         =   "Año"
      ForeColor       =   &H8000000E&
      Height          =   315
      Left            =   525
      TabIndex        =   2
      Top             =   300
      Width           =   465
   End
End
Attribute VB_Name = "frmListadoAnt"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub btnImprimir_Click()
    varHistorico = 1
    varSemanal = 0
    If Trim(txtAnio) = "" Then MsgBox "Es necesario que ingrese el año", vbExclamation: txtAnio.SetFocus
    If Trim(txtSemana) = "" Then MsgBox "Es necesario que ingrese el año", vbExclamation: txtSemana.SetFocus
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
     Dim rsCon As ADODB.Recordset
    Set rsCon = New ADODB.Recordset
    Dim arrCon(1 To 15) As String
    If OptNormal Then
        rs.Open "SELECT distinct Con_Hist, orden FROM historico where Anio_hist = " & txtAnio & " and Sem_Hist = " & txtSemana & " order by orden ", de.cn, adOpenStatic, adLockReadOnly
    Else
        rs.Open "SELECT distinct Con_Hist, orden FROM historicoESPECIAL where Anio_hist = " & txtAnio & " and Sem_Hist = " & txtSemana & " order by orden ", de.cn, adOpenStatic, adLockReadOnly
    End If
    If rs.RecordCount > 15 Then
        'arListadoNom.Field45.Visible = False
        'arListadoNom.Field46.Visible = False
        arListadoNom.Line39.Visible = False
        'arListadoNom.Line40.Visible = False
        arListadoNom.Line44.Visible = False
    Else
        'arListadoNom.Field45.Visible = True
        'arListadoNom.Field46.Visible = True
        arListadoNom.Line39.Visible = True
        'arListadoNom.Line40.Visible = True
        arListadoNom.Line44.Visible = True
    End If
    Dim i As Integer
    If rs.RecordCount = 0 Then
        MsgBox "No hay Registros", vbCritical, "Error"
        Exit Sub
    End If
    
    rs.MoveFirst
    i = 1
    If rs.RecordCount > 15 Then
        Do While i < 16
            arrCon(i) = rs!orden
            rs.MoveNext
            i = i + 1
        Loop
    Else
        Do While i < rs.RecordCount + 1
            arrCon(i) = rs!orden
            rs.MoveNext
            i = i + 1
        Loop
    End If
    Do While i < 16
            If Trim(arrCon(i)) = "" Then arrCon(i) = 0
            i = i + 1
    Loop
    arListadoNom.adoDatos.ConnectionString = de.cn.ConnectionString
    If OptNormal Then
    arListadoNom.Label1 = "Listdo de Nomina Semanal (Historico)"
    arListadoNom.adoDatos.Source = "Select d.cveDepartamento, e.cveEmpleado, e.Empleado, d.departamento,(select distinct fec_hist from HISTORICO  where anio_hist = " & txtAnio & " and sem_hist = " & txtSemana & ")as fecCierre,(select distinct cveUsuario from HISTORICO  where anio_hist = " & txtAnio & " and sem_hist = " & txtSemana & ")as cveUsuario,(select usuario from usuarios where cveusuario=(select distinct cveUsuario from HISTORICO  where anio_hist = " & txtAnio & " and sem_hist = " & txtSemana & "))as Usuario, " & _
                                     "isnull((Select case c.Efecto when 'P'  then n.Per_Hist when 'D' then n.Ded_Hist end as cantidad from Historico n inner join CONCEPTOS c on n.Con_Hist = c.Num_Con where n.orden = " & arrCon(1) & " and n.Emp_Hist = e.cveEmpleado and n.anio_hist = " & txtAnio & " and sem_hist = " & txtSemana & "),  '') as c1, " & _
                                     "isnull((Select case c.Efecto when 'P'  then n.Per_Hist when 'D' then n.Ded_Hist end as cantidad from Historico n inner join CONCEPTOS c on n.Con_Hist = c.Num_Con where n.orden = " & arrCon(2) & " and n.Emp_Hist = e.cveEmpleado and n.anio_hist = " & txtAnio & " and sem_hist = " & txtSemana & "),  '') as c2, " & _
                                     "isnull((Select case c.Efecto when 'P'  then n.Per_Hist when 'D' then n.Ded_Hist end as cantidad from Historico n inner join CONCEPTOS c on n.Con_Hist = c.Num_Con where n.orden = " & arrCon(3) & " and n.Emp_Hist = e.cveEmpleado and n.anio_hist = " & txtAnio & " and sem_hist = " & txtSemana & "),  '') as c3, " & _
                                     "isnull((Select case c.Efecto when 'P'  then n.Per_Hist when 'D' then n.Ded_Hist end as cantidad from Historico n inner join CONCEPTOS c on n.Con_Hist = c.Num_Con where n.orden = " & arrCon(4) & " and n.Emp_Hist = e.cveEmpleado and n.anio_hist = " & txtAnio & " and sem_hist = " & txtSemana & "),  '') as c4, " & _
                                     "isnull((Select case c.Efecto when 'P'  then n.Per_Hist when 'D' then n.Ded_Hist end as canttidad from Historico n inner join CONCEPTOS c on n.Con_Hist = c.Num_Con where n.orden = " & arrCon(5) & " and n.Emp_Hist = e.cveEmpleado and n.anio_hist = " & txtAnio & " and sem_hist = " & txtSemana & "),  '') as c5, " & _
                                     "isnull((Select case c.Efecto when 'P'  then n.Per_Hist when 'D' then n.Ded_Hist end as cantidad from Historico n inner join CONCEPTOS c on n.Con_Hist = c.Num_Con where n.orden = " & arrCon(6) & " and n.Emp_Hist = e.cveEmpleado and n.anio_hist = " & txtAnio & " and sem_hist = " & txtSemana & "),  '') as c6, " & _
                                     "isnull((Select case c.Efecto when 'P'  then n.Per_Hist when 'D' then n.Ded_Hist end as cantidad from Historico n inner join CONCEPTOS c on n.Con_Hist = c.Num_Con where n.orden = " & arrCon(7) & " and n.Emp_Hist = e.cveEmpleado and n.anio_hist = " & txtAnio & " and sem_hist = " & txtSemana & "),  '') as c7, " & _
                                     "isnull((Select case c.Efecto when 'P'  then n.Per_Hist when 'D' then n.Ded_Hist end as cantidad from Historico n inner join CONCEPTOS c on n.Con_Hist = c.Num_Con where n.orden = " & arrCon(8) & " and n.Emp_Hist = e.cveEmpleado and n.anio_hist = " & txtAnio & " and sem_hist = " & txtSemana & "),  '') as c8, " & _
                                     "isnull((Select case c.Efecto when 'P'  then n.Per_Hist when 'D' then n.Ded_Hist end as cantidad from Historico n inner join CONCEPTOS c on n.Con_Hist = c.Num_Con where n.orden = " & arrCon(9) & " and n.Emp_Hist = e.cveEmpleado and n.anio_hist = " & txtAnio & " and sem_hist = " & txtSemana & "),  '') as c9, " & _
                                     "isnull((Select case c.Efecto when 'P'  then n.Per_Hist when 'D' then n.Ded_Hist end as cantidad from Historico n inner join CONCEPTOS c on n.Con_Hist = c.Num_Con where n.orden = " & arrCon(10) & " and n.Emp_Hist = e.cveEmpleado and n.anio_hist = " & txtAnio & " and sem_hist = " & txtSemana & "),  '') as c10, " & _
                                     "isnull((Select case c.Efecto when 'P'  then n.Per_Hist when 'D' then n.Ded_Hist end as cantidad from Historico n inner join CONCEPTOS c on n.Con_Hist = c.Num_Con where n.orden = " & arrCon(11) & " and n.Emp_Hist = e.cveEmpleado and n.anio_hist = " & txtAnio & " and sem_hist = " & txtSemana & "),  '') as c11, " & _
                                     "isnull((Select case c.Efecto when 'P'  then n.Per_Hist when 'D' then n.Ded_Hist end as cantidad from Historico n inner join CONCEPTOS c on n.Con_Hist = c.Num_Con where n.orden = " & arrCon(12) & " and n.Emp_Hist = e.cveEmpleado and n.anio_hist = " & txtAnio & " and sem_hist = " & txtSemana & "),  '') as c12, " & _
                                     "isnull((Select case c.Efecto when 'P'  then n.Per_Hist when 'D' then n.Ded_Hist end as cantidad from Historico n inner join CONCEPTOS c on n.Con_Hist = c.Num_Con where n.orden = " & arrCon(13) & " and n.Emp_Hist = e.cveEmpleado and n.anio_hist = " & txtAnio & " and sem_hist = " & txtSemana & "),  '') as c13, " & _
                                     "isnull((Select case c.Efecto when 'P'  then n.Per_Hist when 'D' then n.Ded_Hist end as cantidad from Historico n inner join CONCEPTOS c on n.Con_Hist = c.Num_Con where n.orden = " & arrCon(14) & " and n.Emp_Hist = e.cveEmpleado and n.anio_hist = " & txtAnio & " and sem_hist = " & txtSemana & "),  '') as c14, " & _
                                     "isnull((Select case c.Efecto when 'P'  then n.Per_Hist when 'D' then n.Ded_Hist end as cantidad from Historico n inner join CONCEPTOS c on n.Con_Hist = c.Num_Con where n.orden = " & arrCon(15) & " and n.Emp_Hist = e.cveEmpleado and n.anio_hist = " & txtAnio & " and sem_hist = " & txtSemana & "),  '') as c15, " & _
                                     "ISNULL((Select SUM(Per_Hist) as percepciones from historico n inner join conceptos c on n.con_hist = c.num_con where n.Emp_Hist = e.cveEmpleado and n.Orden > 15 and c.Num_Con < 50 and n.anio_hist = " & txtAnio & " and sem_hist = " & txtSemana & "), ' ' ) percepciones, " & _
                                     "ISNULL((Select SUM(Per_Hist) as deducciones from historico n inner join conceptos c on n.con_hist = c.num_con where n.Emp_Hist = e.cveEmpleado and n.Orden > 15 and c.Num_Con > 50 and n.anio_hist = " & txtAnio & " and sem_hist = " & txtSemana & "), ' ') deducciones, " & _
                                     "(isnull((Select SUM(isnull(Per_Hist, 0)) from Historico n where Emp_Hist = e.cveEmpleado and Con_Hist < 50 and n.anio_hist = " & txtAnio & " and sem_hist = " & txtSemana & "), 0) - isnull((Select SUM(isnull(ded_hist, 0)) from historico n where Emp_Hist = e.cveEmpleado and Con_Hist >= 50 and n.anio_hist = " & txtAnio & " and sem_hist = " & txtSemana & "), 0)) totalEmp " & _
                                     "from EMPLEADOS e " & _
                                     "inner join deptosnom d on e.departamento = d.cveDepartamento " & _
                                     "where e.cveEmpleado in (Select emp_hist from historico n where  n.anio_hist = " & txtAnio & " and sem_hist = " & txtSemana & ") order by  d.cveDepartamento, e.cveEmpleado"
    Else
    varHistorico = 2
    arListadoNom.Label1 = "Listdo de Nomina Especial (Historico)"
    arListadoNom.adoDatos.Source = "Select d.cveDepartamento, e.cveEmpleado, e.Empleado, d.departamento, " & _
                                     "isnull((Select case c.Efecto when 'P'  then n.Per_Hist when 'D' then n.Ded_Hist end as cantidad from HISTORICOESPECIAL n inner join CONCEPTOS c on n.Con_Hist = c.Num_Con where n.orden = " & arrCon(1) & " and n.Emp_Hist = e.cveEmpleado and n.anio_hist = " & txtAnio & " and sem_hist = " & txtSemana & "),  '') as c1, " & _
                                     "isnull((Select case c.Efecto when 'P'  then n.Per_Hist when 'D' then n.Ded_Hist end as cantidad from HISTORICOESPECIAL n inner join CONCEPTOS c on n.Con_Hist = c.Num_Con where n.orden = " & arrCon(2) & " and n.Emp_Hist = e.cveEmpleado and n.anio_hist = " & txtAnio & " and sem_hist = " & txtSemana & "),  '') as c2, " & _
                                     "isnull((Select case c.Efecto when 'P'  then n.Per_Hist when 'D' then n.Ded_Hist end as cantidad from HISTORICOESPECIAL n inner join CONCEPTOS c on n.Con_Hist = c.Num_Con where n.orden = " & arrCon(3) & " and n.Emp_Hist = e.cveEmpleado and n.anio_hist = " & txtAnio & " and sem_hist = " & txtSemana & "),  '') as c3, " & _
                                     "isnull((Select case c.Efecto when 'P'  then n.Per_Hist when 'D' then n.Ded_Hist end as cantidad from HISTORICOESPECIAL n inner join CONCEPTOS c on n.Con_Hist = c.Num_Con where n.orden = " & arrCon(4) & " and n.Emp_Hist = e.cveEmpleado and n.anio_hist = " & txtAnio & " and sem_hist = " & txtSemana & "),  '') as c4, " & _
                                     "isnull((Select case c.Efecto when 'P'  then n.Per_Hist when 'D' then n.Ded_Hist end as canttidad from HISTORICOESPECIAL n inner join CONCEPTOS c on n.Con_Hist = c.Num_Con where n.orden = " & arrCon(5) & " and n.Emp_Hist = e.cveEmpleado and n.anio_hist = " & txtAnio & " and sem_hist = " & txtSemana & "),  '') as c5, " & _
                                     "isnull((Select case c.Efecto when 'P'  then n.Per_Hist when 'D' then n.Ded_Hist end as cantidad from HISTORICOESPECIAL n inner join CONCEPTOS c on n.Con_Hist = c.Num_Con where n.orden = " & arrCon(6) & " and n.Emp_Hist = e.cveEmpleado and n.anio_hist = " & txtAnio & " and sem_hist = " & txtSemana & "),  '') as c6, " & _
                                     "isnull((Select case c.Efecto when 'P'  then n.Per_Hist when 'D' then n.Ded_Hist end as cantidad from HISTORICOESPECIAL n inner join CONCEPTOS c on n.Con_Hist = c.Num_Con where n.orden = " & arrCon(7) & " and n.Emp_Hist = e.cveEmpleado and n.anio_hist = " & txtAnio & " and sem_hist = " & txtSemana & "),  '') as c7, " & _
                                     "isnull((Select case c.Efecto when 'P'  then n.Per_Hist when 'D' then n.Ded_Hist end as cantidad from HISTORICOESPECIAL n inner join CONCEPTOS c on n.Con_Hist = c.Num_Con where n.orden = " & arrCon(8) & " and n.Emp_Hist = e.cveEmpleado and n.anio_hist = " & txtAnio & " and sem_hist = " & txtSemana & "),  '') as c8, " & _
                                     "isnull((Select case c.Efecto when 'P'  then n.Per_Hist when 'D' then n.Ded_Hist end as cantidad from HISTORICOESPECIAL n inner join CONCEPTOS c on n.Con_Hist = c.Num_Con where n.orden = " & arrCon(9) & " and n.Emp_Hist = e.cveEmpleado and n.anio_hist = " & txtAnio & " and sem_hist = " & txtSemana & "),  '') as c9, " & _
                                     "isnull((Select case c.Efecto when 'P'  then n.Per_Hist when 'D' then n.Ded_Hist end as cantidad from HISTORICOESPECIAL n inner join CONCEPTOS c on n.Con_Hist = c.Num_Con where n.orden = " & arrCon(10) & " and n.Emp_Hist = e.cveEmpleado and n.anio_hist = " & txtAnio & " and sem_hist = " & txtSemana & "),  '') as c10, " & _
                                     "isnull((Select case c.Efecto when 'P'  then n.Per_Hist when 'D' then n.Ded_Hist end as cantidad from HISTORICOESPECIAL n inner join CONCEPTOS c on n.Con_Hist = c.Num_Con where n.orden = " & arrCon(11) & " and n.Emp_Hist = e.cveEmpleado and n.anio_hist = " & txtAnio & " and sem_hist = " & txtSemana & "),  '') as c11, " & _
                                     "isnull((Select case c.Efecto when 'P'  then n.Per_Hist when 'D' then n.Ded_Hist end as cantidad from HISTORICOESPECIAL n inner join CONCEPTOS c on n.Con_Hist = c.Num_Con where n.orden = " & arrCon(12) & " and n.Emp_Hist = e.cveEmpleado and n.anio_hist = " & txtAnio & " and sem_hist = " & txtSemana & "),  '') as c12, " & _
                                     "isnull((Select case c.Efecto when 'P'  then n.Per_Hist when 'D' then n.Ded_Hist end as cantidad from HISTORICOESPECIAL n inner join CONCEPTOS c on n.Con_Hist = c.Num_Con where n.orden = " & arrCon(13) & " and n.Emp_Hist = e.cveEmpleado and n.anio_hist = " & txtAnio & " and sem_hist = " & txtSemana & "),  '') as c13, " & _
                                     "isnull((Select case c.Efecto when 'P'  then n.Per_Hist when 'D' then n.Ded_Hist end as cantidad from HISTORICOESPECIAL n inner join CONCEPTOS c on n.Con_Hist = c.Num_Con where n.orden = " & arrCon(14) & " and n.Emp_Hist = e.cveEmpleado and n.anio_hist = " & txtAnio & " and sem_hist = " & txtSemana & "),  '') as c14, " & _
                                     "isnull((Select case c.Efecto when 'P'  then n.Per_Hist when 'D' then n.Ded_Hist end as cantidad from HISTORICOESPECIAL n inner join CONCEPTOS c on n.Con_Hist = c.Num_Con where n.orden = " & arrCon(15) & " and n.Emp_Hist = e.cveEmpleado and n.anio_hist = " & txtAnio & " and sem_hist = " & txtSemana & "),  '') as c15, " & _
                                     "ISNULL((Select SUM(Per_Hist) as percepciones from HISTORICOESPECIAL n inner join conceptos c on n.con_hist = c.num_con where n.Emp_Hist = e.cveEmpleado and n.Orden > 15 and c.Num_Con < 50 and n.anio_hist = " & txtAnio & " and sem_hist = " & txtSemana & "), ' ' ) percepciones, " & _
                                     "ISNULL((Select SUM(Per_Hist) as deducciones from HISTORICOESPECIAL n inner join conceptos c on n.con_hist = c.num_con where n.Emp_Hist = e.cveEmpleado and n.Orden > 15 and c.Num_Con > 50 and n.anio_hist = " & txtAnio & " and sem_hist = " & txtSemana & "), ' ') deducciones, " & _
                                     "(isnull((Select SUM(isnull(Per_Hist, 0)) from HISTORICOESPECIAL n where Emp_Hist = e.cveEmpleado and Con_Hist < 50 and n.anio_hist = " & txtAnio & " and sem_hist = " & txtSemana & "), 0) - isnull((Select SUM(isnull(ded_hist, 0)) from HISTORICOESPECIAL n where Emp_Hist = e.cveEmpleado and Con_Hist >= 50 and n.anio_hist = " & txtAnio & " and sem_hist = " & txtSemana & "), 0)) totalEmp " & _
                                     "from EMPLEADOS e " & _
                                     "inner join deptosnom d on e.departamento = d.cveDepartamento " & _
                                     "where e.cveEmpleado in (Select emp_hist from HISTORICOESPECIAL n where  n.anio_hist = " & txtAnio & " and sem_hist = " & txtSemana & ") order by  d.cveDepartamento, e.cveEmpleado"

    
    
    
    End If
    arListadoNom.Field2 = txtSemana
    arListadoNom.Field48 = txtAnio
    arListadoNom.Show
End Sub

Private Sub Form_Load()
    txtAnio = FuncionesGlobales.AñoServidor
End Sub

Private Sub txtAnio_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtSemana.SetFocus: Exit Sub
    ValidaSoloEntero KeyAscii
End Sub


Private Sub txtSemana_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then btnImprimir.SetFocus: Exit Sub
    ValidaSoloEntero KeyAscii
End Sub
