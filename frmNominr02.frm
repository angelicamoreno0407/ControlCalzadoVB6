VERSION 5.00
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmNominr02 
   BackColor       =   &H8000000D&
   Caption         =   "Impresión de Sobres de Nómina"
   ClientHeight    =   11685
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   7950
   LinkTopic       =   "Form1"
   ScaleHeight     =   11685
   ScaleWidth      =   7950
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton btnGuardar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "&Guardar"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   6975
      Picture         =   "frmNominr02.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   32
      Top             =   9750
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.TextBox txtLeyendaEspecial 
      Height          =   990
      Left            =   225
      MaxLength       =   500
      MultiLine       =   -1  'True
      TabIndex        =   30
      Top             =   9600
      Visible         =   0   'False
      Width           =   6690
   End
   Begin VB.Frame Frame5 
      BackColor       =   &H8000000D&
      Caption         =   "Formato"
      ForeColor       =   &H00FFFFFF&
      Height          =   1365
      Left            =   150
      TabIndex        =   27
      Top             =   7500
      Visible         =   0   'False
      Width           =   2190
      Begin VB.OptionButton optI 
         BackColor       =   &H8000000D&
         Caption         =   "Imprenta continuo"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   150
         TabIndex        =   29
         Top             =   825
         Value           =   -1  'True
         Width           =   1590
      End
      Begin VB.OptionButton optP 
         BackColor       =   &H8000000D&
         Caption         =   "Papeleta"
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   150
         TabIndex        =   28
         Top             =   300
         Width           =   1590
      End
   End
   Begin VB.OptionButton OptEmpleado 
      BackColor       =   &H8000000D&
      Caption         =   "Empleado"
      ForeColor       =   &H8000000E&
      Height          =   315
      Left            =   2775
      TabIndex        =   26
      Top             =   1275
      Width           =   1965
   End
   Begin VB.OptionButton OptDepartamento 
      BackColor       =   &H8000000D&
      Caption         =   "Departamento"
      ForeColor       =   &H8000000E&
      Height          =   315
      Left            =   450
      TabIndex        =   25
      Top             =   1275
      Value           =   -1  'True
      Width           =   1890
   End
   Begin VB.Frame Frame4 
      BackColor       =   &H8000000D&
      Caption         =   "Empleado"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1440
      Left            =   150
      TabIndex        =   21
      Top             =   2025
      Visible         =   0   'False
      Width           =   7665
      Begin VB.TextBox txtEmpleado 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   1455
         MaxLength       =   5
         TabIndex        =   22
         Top             =   420
         Width           =   615
      End
      Begin VB.Label lblEmpleado 
         BackStyle       =   0  'Transparent
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   2175
         TabIndex        =   24
         Top             =   540
         Width           =   5070
      End
      Begin VB.Label Label7 
         BackStyle       =   0  'Transparent
         Caption         =   "Empleado:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   255
         TabIndex        =   23
         Top             =   540
         Width           =   1215
      End
   End
   Begin VB.Frame Frame3 
      BackColor       =   &H8000000D&
      Caption         =   "Periodo de Pago"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1590
      Left            =   150
      TabIndex        =   14
      Top             =   5100
      Width           =   7665
      Begin MSComCtl2.DTPicker dtpAl 
         Height          =   375
         Left            =   2745
         TabIndex        =   15
         Top             =   450
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   661
         _Version        =   393216
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   70385665
         CurrentDate     =   38345
      End
      Begin MSComCtl2.DTPicker dtpDel 
         Height          =   375
         Left            =   705
         TabIndex        =   16
         Top             =   450
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   661
         _Version        =   393216
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   70385665
         CurrentDate     =   38345
      End
      Begin MSComCtl2.DTPicker dtpRecibo 
         Height          =   375
         Left            =   1875
         TabIndex        =   19
         Top             =   1050
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   661
         _Version        =   393216
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   70385665
         CurrentDate     =   38345
      End
      Begin VB.Label Label6 
         BackStyle       =   0  'Transparent
         Caption         =   "Fecha Recibo:"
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
         Left            =   225
         TabIndex        =   20
         Top             =   1125
         Width           =   1545
      End
      Begin VB.Label Label5 
         BackStyle       =   0  'Transparent
         Caption         =   "Al:"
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
         Left            =   2385
         TabIndex        =   18
         Top             =   450
         Width           =   255
      End
      Begin VB.Label Label4 
         BackStyle       =   0  'Transparent
         Caption         =   "Del:"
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
         Left            =   225
         TabIndex        =   17
         Top             =   450
         Width           =   495
      End
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H8000000D&
      Caption         =   "Departamentos"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1440
      Left            =   150
      TabIndex        =   9
      Top             =   2025
      Width           =   7665
      Begin VB.TextBox txtDep 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   1530
         MaxLength       =   2
         TabIndex        =   11
         Top             =   510
         Width           =   615
      End
      Begin VB.CheckBox Check1 
         BackColor       =   &H8000000D&
         Caption         =   "Imprimir Todos"
         ForeColor       =   &H00FFFFFF&
         Height          =   465
         Left            =   300
         TabIndex        =   10
         Top             =   915
         Width           =   1440
      End
      Begin VB.Label Label3 
         BackStyle       =   0  'Transparent
         Caption         =   "Depto. No."
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   330
         TabIndex        =   13
         Top             =   630
         Width           =   1215
      End
      Begin VB.Label lblCor 
         BackStyle       =   0  'Transparent
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   2250
         TabIndex        =   12
         Top             =   600
         Width           =   5070
      End
   End
   Begin VB.CheckBox chkFiscal 
      BackColor       =   &H8000000D&
      Caption         =   "Imprimir Fiscal"
      ForeColor       =   &H00FFFFFF&
      Height          =   465
      Left            =   225
      TabIndex        =   8
      Top             =   6825
      Width           =   2115
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H8000000D&
      Caption         =   "Tipo Nomina"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1365
      Left            =   150
      TabIndex        =   5
      Top             =   3600
      Width           =   7665
      Begin VB.OptionButton OptNormal 
         BackColor       =   &H8000000D&
         Caption         =   "Normal"
         ForeColor       =   &H00FFFFFF&
         Height          =   390
         Left            =   300
         TabIndex        =   7
         Top             =   300
         Value           =   -1  'True
         Width           =   4590
      End
      Begin VB.OptionButton OptEspecial 
         BackColor       =   &H8000000D&
         Caption         =   "Especial"
         ForeColor       =   &H00FFFFFF&
         Height          =   390
         Left            =   300
         TabIndex        =   6
         Top             =   900
         Width           =   5040
      End
   End
   Begin VB.CommandButton cmdImprime 
      BackColor       =   &H00C0FFFF&
      Caption         =   "&Imprimir"
      CausesValidation=   0   'False
      Height          =   615
      Left            =   3975
      Picture         =   "frmNominr02.frx":05EB
      Style           =   1  'Graphical
      TabIndex        =   2
      ToolTipText     =   "Imprimir"
      Top             =   7500
      Width           =   1095
   End
   Begin VB.CommandButton cmdSalir 
      BackColor       =   &H00C0FFFF&
      Caption         =   "&Salir"
      CausesValidation=   0   'False
      Height          =   615
      Left            =   5475
      Picture         =   "frmNominr02.frx":0735
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   7500
      Width           =   1095
   End
   Begin VB.TextBox txtSem 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   1380
      MaxLength       =   2
      TabIndex        =   0
      Top             =   600
      Width           =   615
   End
   Begin VB.Label Label9 
      Caption         =   "Leyenda Papeleta Periodo Especial"
      Height          =   240
      Left            =   300
      TabIndex        =   31
      Top             =   9375
      Visible         =   0   'False
      Width           =   2790
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      BackColor       =   &H0080FFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "SOBRES DE NOMINA"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   135
      TabIndex        =   4
      Top             =   120
      Width           =   7665
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "Semana No."
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   180
      TabIndex        =   3
      Top             =   600
      Width           =   1215
   End
End
Attribute VB_Name = "frmNominr02"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Clave, punto As String
Dim alta As Boolean
Dim book
Dim Pun As Integer
Dim var As String
Dim Total(1 To 11) As Double
Dim rsvwNomina2 As ADODB.Recordset
Dim rsSobres As ADODB.Recordset
Dim rsDepartamentos As ADODB.Recordset
Dim rsgeneral As ADODB.Recordset
Dim rsVales As ADODB.Recordset
Dim rsValesHistorico As ADODB.Recordset
Dim rsar As ADODB.Recordset
Dim verificaRecibos As ADODB.Recordset
Dim RSCONFIG As ADODB.Recordset
Dim ciudad


Private Sub btnGuardar_Click()
de.cn.Execute "Update configuraciones set leyendaNominaEspecial= '" & txtLeyendaEspecial.Text & " '"
LeyendaNOmina = txtLeyendaEspecial
LeyendaNominaEspecial = txtLeyendaEspecial
MsgBox "Guardado Correctamente", vbInformation, "Ccalzado"
End Sub

Private Sub Check1_Click()
txtDep = ""
lblCor = ""
 
End Sub





Private Sub chkFiscal_Click()
If chkFiscal.Value = 1 Then Frame5.Visible = True Else Frame5.Visible = False
End Sub

' las medidas del papel son 3250 X 1020 mm para elite kids


Private Sub cmdimprime_click()
If chkFiscal.Value = 1 And optI.Value = True Then
    Imprime_chkfiscal2
Else
    Imprime_chkfiscal
End If
If OptEspecial Then LeyendaNOmina = txtLeyendaEspecial

End Sub

Private Sub Imprime_chkfiscal()
    'variable para ver de donde tomo los datos para ver si es fija o variable
    Dim origen, tamaño, pr, Dc
    Set rsar = New ADODB.Recordset
    On Error Resume Next 'GoTo error
   Dim varEmpl
   varEmpl = ""
   Dim varEmpl2
   varEmpl2 = ""
    If OptEmpleado Then
        varEmpl = "where emp_nom= " & txtEmpleado & " "
        varEmpl2 = " and e.cveempleado= " & txtEmpleado & ""
    End If
    'borra la tabla temporal en caso de que exista
    
    de.cn.Execute "if (OBJECT_ID('tempdb.dbo.#nominafija')) is not null     drop table #nominafija"
    'de.cn.Execute "delete from #nominafija" 'para probar si si borra o no
    
    'origen de los datos, con la union o con la vista simple
    If RSCONFIG!tamañofijopapeleta Then
        origen = "vwnominafijaunida"
        Dim rstamper As ADODB.Recordset
        Dim rstamded As ADODB.Recordset
        Set rstamper = New ADODB.Recordset
        Set rstamded = New ADODB.Recordset
        rstamper.Open "Select max(cantidad) as c from vwcantidadconceptospercepcion", de.cn, adOpenKeyset, adLockReadOnly
        If rstamper.RecordCount > 0 Then
            pr = rstamper!c
        Else
            pr = 0
        End If
        rstamded.Open "Select max(cantidad) as c from vwcantidadconceptosdeduccion", de.cn, adOpenKeyset, adLockReadOnly
        If rstamded.RecordCount > 0 Then
            Dc = rstamded!c
        Else
            Dc = 0
        End If
        rstamper.Close
        rstamded.Close
        If pr > Dc Then
            tamaño = pr
        Else
            tamaño = Dc
        End If
        
    End If
    If RSCONFIG!tamañovariablepapeleta Then
        origen = "vwnominavariable"
        tamaño = 0
    End If
        
    Dim varFis
    If Trim(txtSem) = "" Then MsgBox "Ingrese el numero de periodo o semana", vbExclamation: Exit Sub
    If OptEmpleado Then
        Check1.Value = 1
    
    End If
    If Check1.Value = 0 Then
        If Trim(txtDep) = "" Then
            MsgBox "Ingrese la clave del departamento", vbExclamation: Exit Sub
        Else
            If lblCor = "" Then
                rsDepartamentos.MoveFirst
                rsDepartamentos.Find " cveDepartamento = " & txtDep & ""
                If rsDepartamentos.EOF Then
                   lblCor.Caption = "No Exis"
                   MsgBox "No Existe este departamento", vbCritical
                   Exit Sub
                Else
                   lblCor.Caption = rsDepartamentos!Departamento
                End If
            End If
        End If
    End If
    Dim FiltroFis
    FiltroFis = ""
   If chkFiscal.Visible Then
    If chkFiscal.Value = 1 Then
        'FiltroFis = "and con.fiscal=1" caambio por lo del sobre
        FiltroFis = " and  fiscal=1 "
        origen = " vwnominavariablefiscal "
    End If
   End If
   Dim rscantidadC As ADODB.Recordset
   Set rscantidadC = New ADODB.Recordset
   rscantidadC.Open "select max(cantidad)as cant from vwCantidadconceptos", de.cn, adOpenKeyset, adLockReadOnly
   Dim cantC
   cantC = rscantidadC!cant
   CantCPublic = cantC
   OrigenPublic = origen
   rscantidadC.Close
    If OptNormal Then
        If Check1 Then
            'primero creo la tabla temporal
            
            de.cn.Execute "CREATE TABLE #nominafija([Emp_Nom] [int] NULL, [Con_Nom] [int] NULL, [Fij_Nom] [tinyint] NULL, [Per_Nom] [float] NULL,[Ded_Nom] [float] NULL,[CveEmpleado] [int] NOT NULL,[Empleado] [varchar](250) NULL,[Departamento] [varchar](50) NULL,[Num_Con] [int] NOT NULL,[Des_Con] [varchar](50) NULL,[Fijo] [smallint] NULL,[Reservado] [smallint] NULL,[Efecto] [varchar](5) NULL, [Habilitado] [tinyint] NULL,[Interes] [smallint] NULL,[Conint] [int] NULL,[Orden] [smallint] NULL,[Esint] [smallint] NULL,[Fiscal] [smallint] NULL)"
            Dim rsbusemp As ADODB.Recordset
            Set rsbusemp = New ADODB.Recordset
            rsbusemp.Open "Select distinct emp_nom from nomina " & varEmpl & " ", de.cn, adOpenKeyset, adLockReadOnly
            Dim c
            de.cn.Execute "truncate table #nominafija "
            For c = 1 To rsbusemp.RecordCount
                de.cn.Execute "insert into #nominafija select top(" & cantC & ") * from " & origen & " where emp_nom=" & rsbusemp!emp_nom & " " & FiltroFis & "  order by departamento,cveEmpleado,con_nom"
                rsbusemp.MoveNext
            Next c
            var = "select nf.*, e.nombre as patron,e.calle,e.numint,e.colonia,e.registropatronal,e.rfc,e.numext,ep.rfc as rfcemp,ep.NumIMSS,case when ep.estatus='I' then ep.fingreso else ep.freingreso end as fingreso from #nominafija as nf cross join empresa as e inner join empleados ep on ep.cveempleado=nf.emp_nom order by departamento,cveEmpleado,con_nom"
            
            varFis = "Select  e.cveEmpleado, e.empleado, d.cveDepartamento, con.Num_Con,con.Des_Con, n.Per_Nom,n.Ded_Nom,( n.Per_Nom-n.Ded_Nom) as net_nom, " & _
                    "str( n.Per_Nom)as perL ,str(n.Ded_Nom) as dedL,str( n.Per_Nom-n.Ded_Nom) as netL " & _
                    "from nomina n inner join empleados e on n.emp_nom = e.cveEmpleado " & _
                    "inner join deptosnom d on e.departamento = d.cveDepartamento " & _
                    "inner join conceptos con on n.con_nom = con.num_con " & _
                    "where e.estatus <> 'B' " & FiltroFis & " " & varEmpl2 & " order by e.departamento, e.cveEmpleado, con.num_con"
         Else
                                
            de.cn.Execute "CREATE TABLE #nominafija([Emp_Nom] [int] NULL, [Con_Nom] [int] NULL, [Fij_Nom] [tinyint] NULL, [Per_Nom] [float] NULL,[Ded_Nom] [float] NULL,[CveEmpleado] [int] NOT NULL,[Empleado] [varchar](250) NULL,[Departamento] [varchar](50) NULL,[Num_Con] [int] NOT NULL,[Des_Con] [varchar](50) NULL,[Fijo] [smallint] NULL,[Reservado] [smallint] NULL,[Efecto] [varchar](5) NULL, [Habilitado] [tinyint] NULL,[Interes] [smallint] NULL,[Conint] [int] NULL,[Orden] [smallint] NULL,[Esint] [smallint] NULL,[Fiscal] [smallint] NULL)"
            Dim rsbusemp2 As ADODB.Recordset
            Set rsbusemp2 = New ADODB.Recordset
            rsbusemp2.Open "Select distinct emp_nom from nomina " & varEmpl & " ", de.cn, adOpenKeyset, adLockReadOnly
            Dim C2
            For C2 = 1 To rsbusemp2.RecordCount
                de.cn.Execute "insert into #nominafija select top(" & cantC & ") * from " & origen & " where Departamento = '" & lblCor & "' and emp_nom=" & rsbusemp2!emp_nom & "   order by departamento,cveEmpleado,con_nom"
                rsbusemp2.MoveNext
            Next C2
            var = "select nf.*, e.nombre as patron,e.calle,e.numint,e.colonia,e.registropatronal,e.rfc,e.numext,ep.rfc as rfcemp,ep.NumIMSS,case when ep.estatus='I' then ep.fingreso else ep.freingreso end as fingreso from #nominafija as nf cross join empresa as e inner join empleados ep on ep.cveempleado=nf.emp_nom order by departamento,cveEmpleado,con_nom"
              Dim rst As ADODB.Recordset
              Set rst = New ADODB.Recordset
              rst.Open "select * from #nominafija", de.cn, adOpenKeyset, adLockPessimistic
            varFis = "Select  e.cveEmpleado, e.empleado, d.cveDepartamento, con.Num_Con,con.Des_Con, n.Per_Nom,n.Ded_Nom,( n.Per_Nom-n.Ded_Nom) as net_nom, " & _
                    "str( n.Per_Nom)as perL ,str(n.Ded_Nom) as dedL,str( n.Per_Nom-n.Ded_Nom) as netL " & _
                    "from nomina n inner join empleados e on n.emp_nom = e.cveEmpleado " & _
                    "inner join deptosnom d on e.departamento = d.cveDepartamento " & _
                    "inner join conceptos con on n.con_nom = con.num_con " & _
                    "where d.cveDepartamento = " & Val(txtDep) & " and e.estatus <> 'B' " & FiltroFis & " order by e.departamento, e.cveEmpleado, con.num_con"
        End If
    Else
        If Check1 Then
            var = "Select n.*, e.cveEmpleado, e.empleado, d.departamento, con.* , emp.nombre as patron,emp.calle,emp.numint,emp.numext,emp.colonia,emp.registropatronal,emp.rfc,e.rfc as rfcemp,e.numimss,case when e.estatus='I' then e.fingreso else e.freingreso end as fingreso from nominaespecial n cross join empresa as emp inner join empleados e on n.emp_nom = e.cveEmpleado " & _
                                "inner join deptosnom d on e.departamento = d.cveDepartamento " & _
                                "inner join conceptos con on n.con_nom = con.num_con " & _
                                " where e.estatus <> 'B' " & FiltroFis & " " & varEmpl2 & " order by e.departamento, e.cveEmpleado, con.num_con"
                                
            varFis = "Select  e.cveEmpleado, e.empleado, d.cveDepartamento, con.Num_Con,con.Des_Con, n.Per_Nom,n.Ded_Nom,( n.Per_Nom-n.Ded_Nom) as net_nom, " & _
                    "str( n.Per_Nom)as perL ,str(n.Ded_Nom) as dedL,str( n.Per_Nom-n.Ded_Nom) as netL " & _
                    "from nominaespecial n inner join empleados e on n.emp_nom = e.cveEmpleado " & _
                    "inner join deptosnom d on e.departamento = d.cveDepartamento " & _
                    "inner join conceptos con on n.con_nom = con.num_con " & _
                    "where e.estatus <> 'B' " & FiltroFis & " " & varEmpl2 & " order by e.departamento, e.cveEmpleado, con.num_con"
            
         Else
            var = "Select n.*, e.cveEmpleado, e.empleado, d.departamento, con.*, emp.nombre as patron,emp.calle,emp.numint,emp.numext,emp.colonia,emp.registropatronal,emp.rfc,e.rfc as rfcemp,e.numimss,case when e.estatus='I' then e.fingreso else e.freingreso end as fingreso from nominaespecial n cross join empresa as emp inner join empleados e on n.emp_nom = e.cveEmpleado " & _
                                "inner join deptosnom d on e.departamento = d.cveDepartamento " & _
                                "inner join conceptos con on n.con_nom = con.num_con " & _
                                " where d.cveDepartamento = " & Val(txtDep) & " and e.estatus <> 'B' " & FiltroFis & " order by e.departamento, e.cveEmpleado, con.num_con"
                                
            varFis = "Select  e.cveEmpleado, e.empleado, d.cveDepartamento, con.Num_Con,con.Des_Con, n.Per_Nom,n.Ded_Nom,( n.Per_Nom-n.Ded_Nom) as net_nom, " & _
                    "str( n.Per_Nom)as perL ,str(n.Ded_Nom) as dedL,str( n.Per_Nom-n.Ded_Nom) as netL " & _
                    "from nominaespecial n inner join empleados e on n.emp_nom = e.cveEmpleado " & _
                    "inner join deptosnom d on e.departamento = d.cveDepartamento " & _
                    "inner join conceptos con on n.con_nom = con.num_con " & _
                    "where d.cveDepartamento = " & Val(txtDep) & " and e.estatus <> 'B' " & FiltroFis & " order by e.departamento, e.cveEmpleado, con.num_con"
        End If
    
    End If
    'rsar.Close
    rsar.Open var, de.cn, adOpenStatic, adLockReadOnly
    If rsar.RecordCount = 0 Then
'    Dim rsnf As ADODB.Recordset
'    Set rsnf = New ADODB.Recordset
'    rsnf.Open "select * from #nominafija", de.cn, adOpenKeyset, adLockPessimistic
        de.cn.Execute "drop table #nominafija"
        MsgBox "No hay registros en este departamento", vbInformation
        
        Exit Sub
    End If
    If chkFiscal.Visible And chkFiscal.Value = 1 Then
'Esto queda suspendido por el momento
'        de.cn.Execute "delete from sobres"
'        de.cn.Execute " insert into sobres " & varFis & ""
'
'
'        Dim RSPRU As ADODB.Recordset
'        Set RSPRU = New ADODB.Recordset
'
'
'        RSPRU.Open "select count(emp_sobr) AS CANT, Emp_Sobr,Nom_Sobr,dep_sobr from sobres group by Emp_Sobr, Nom_Sobr,dep_sobr", de.cn, adOpenKeyset, adLockOptimistic
'        Dim cc, ins, ci
'
'        For cc = 1 To RSPRU.RecordCount
'            ins = 9 - RSPRU!cant
'            For ci = 1 To ins
'                de.cn.Execute " insert into sobres values(" & RSPRU!emp_sobr & ", '" & RSPRU!nom_sobr & "', " & RSPRU!dep_sobr & ", 9999,'', 0,0,0,'' ,'','') "
'            Next ci
'            RSPRU.MoveNext
'        Next cc
'        'Papel Nomina Sobre Alto 10.17  ancho 33
'        'Recordar que la cadena de conexion para este tipo de reportes debe contener msShape
'
'        de.rscmSobres_Grouping.Close
'        de.Commands.Item("cmSobres_Grouping").CommandText = "SHAPE {SELECT * FROM SOBRES order by nom_sobr,con_sobr}  AS cmSobres COMPUTE cmSobres BY 'Emp_Sobr','Nom_Sobr'"
'
'        de.cmSobres_Grouping
'
'
'        drNominr02.Sections("cmsobres_grouping_HEADER").Controls("lblSEM").Caption = frmNominr02.txtSem.Text
'        drNominr02.Sections("cmsobres_grouping_HEADER").Controls("lbldep").Caption = frmNominr02.lblCor.Caption
'        drNominr02.Sections("cmsobres_grouping_HEADER").Controls("lblSEM2").Caption = frmNominr02.txtSem.Text
'        drNominr02.Sections("cmsobres_grouping_HEADER").Controls("lbldep2").Caption = frmNominr02.lblCor.Caption
'        drNominr02.Sections("cmsobres_grouping_HEADER").Controls("fecha").Caption = frmNominr02.dtpAl.Value
'
'
'
'
'        drNominr02.Sections("cmsobres_grouping_FOOTER").Controls("dtpDel").Caption = frmNominr02.dtpDel.Value
'        drNominr02.Sections("cmsobres_grouping_FOOTER").Controls("dtpal").Caption = frmNominr02.dtpAl.Value
'        drNominr02.Show
        
'suspendido por el momento
                
                arPapeletaColumnasAmpliado.ado.ConnectionString = de.cn.ConnectionString
                arPapeletaColumnasAmpliado.ado.Source = var
                arPapeletaColumnasAmpliado.ado.Recordset = rsar
                arPapeletaColumnasAmpliado.Field3 = txtSem
                arPapeletaColumnasAmpliado.Field4 = dtpDel.Value
                arPapeletaColumnasAmpliado.Field5 = dtpAl.Value
                arPapeletaColumnasAmpliado.GroupHeader1.Height = arPapeletaColumnasAmpliado.GroupHeader1.Height + (220 * tamaño)
                arPapeletaColumnasAmpliado.lblFecha = ciudad + " a " + FormatDateTime(dtpRecibo.Value, vbLongDate)
                arPapeletaColumnasAmpliado.Show
    
    Else
        If RSCONFIG!formato2nomina Then
            If OptEspecial Then
                arPapeleta.ado.ConnectionString = de.cn.ConnectionString
                arPapeleta.ado.Source = var
                arPapeleta.ado.Recordset = rsar
                arPapeleta.Field3 = txtSem
                arPapeleta.Field4 = dtpDel.Value
                arPapeleta.Field5 = dtpAl.Value
                
                arPapeleta.Show

            
            Else
                arPapeletaColumnas.ado.ConnectionString = de.cn.ConnectionString
                arPapeletaColumnas.ado.Source = var
                arPapeletaColumnas.ado.Recordset = rsar
                arPapeletaColumnas.Field3 = txtSem
                arPapeletaColumnas.Field4 = dtpDel.Value
                arPapeletaColumnas.Field5 = dtpAl.Value
                arPapeletaColumnas.GroupHeader1.Height = arPapeletaColumnas.GroupHeader1.Height + (283 * tamaño)
                arPapeletaColumnas.Show
            End If
        End If
        If RSCONFIG!formato3nomina Then
            If OptEspecial Then
                arPapeleta.ado.ConnectionString = de.cn.ConnectionString
                arPapeleta.ado.Source = var
                arPapeleta.ado.Recordset = rsar
                arPapeleta.Field3 = txtSem
                arPapeleta.Field4 = dtpDel.Value
                arPapeleta.Field5 = dtpAl.Value
                
                arPapeleta.Show

            
            Else
                arPapeletaColumnasAmpliado.ado.ConnectionString = de.cn.ConnectionString
                arPapeletaColumnasAmpliado.ado.Source = var
                arPapeletaColumnasAmpliado.ado.Recordset = rsar
                arPapeletaColumnasAmpliado.Field3 = txtSem
                arPapeletaColumnasAmpliado.Field4 = dtpDel.Value
                arPapeletaColumnasAmpliado.Field5 = dtpAl.Value
                arPapeletaColumnasAmpliado.GroupHeader1.Height = arPapeletaColumnasAmpliado.GroupHeader1.Height + (220 * tamaño)
                arPapeletaColumnasAmpliado.lblFecha = ciudad + " a " + FormatDateTime(dtpRecibo.Value, vbLongDate)
                arPapeletaColumnasAmpliado.Show
            End If
        End If
        If RSCONFIG!formato4nomina Then
            If OptEspecial Then
                arPapeletaColumnasPleca.ado.ConnectionString = de.cn.ConnectionString
                arPapeletaColumnasPleca.ado.Source = var
                arPapeletaColumnasPleca.ado.Recordset = rsar
                arPapeletaColumnasPleca.Field32 = txtSem
                arPapeletaColumnasPleca.Field31 = dtpDel.Value
                arPapeletaColumnasPleca.Field30 = dtpAl.Value
                arPapeletaColumnasPleca.GroupHeader1.Height = 3400 'arPapeletaColumnasAmpliado.GroupHeader1.Height + (220 * tamaño)
                'arPapeletaColumnasPleca.lblFecha = ciudad + " a " + FormatDateTime(dtpRecibo.Value, vbLongDate)
                arPapeletaColumnasPleca.Show

            
            Else
                arPapeletaColumnasPleca.ado.ConnectionString = de.cn.ConnectionString
                arPapeletaColumnasPleca.ado.Source = var
                arPapeletaColumnasPleca.ado.Recordset = rsar
                arPapeletaColumnasPleca.Field32 = txtSem
                arPapeletaColumnasPleca.Field31 = dtpDel.Value
                arPapeletaColumnasPleca.Field30 = dtpAl.Value
                arPapeletaColumnasPleca.GroupHeader1.Height = 3400 'arPapeletaColumnasAmpliado.GroupHeader1.Height + (220 * tamaño)
                'arPapeletaColumnasPleca.lblFecha = ciudad + " a " + FormatDateTime(dtpRecibo.Value, vbLongDate)
                arPapeletaColumnasPleca.Show
            End If
        End If
        
        If RSCONFIG!formato1nomina Then
            arPapeleta.ado.ConnectionString = de.cn.ConnectionString
            arPapeleta.ado.Source = var
            arPapeleta.ado.Recordset = rsar
            arPapeleta.Field3 = txtSem
            arPapeleta.Field4 = dtpDel.Value
            arPapeleta.Field5 = dtpAl.Value
            
            arPapeleta.Show
        
        
        End If
        de.cn.Execute "drop table #nominafija"
    End If
   ' RSCONFIG.Close
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"

End Sub

Private Sub Imprime_chkfiscal2()
 'variable para ver de donde tomo los datos para ver si es fija o variable
    Dim origen, tamaño, pr, Dc
    Set rsar = New ADODB.Recordset
    On Error Resume Next 'GoTo error
   Dim varEmpl
   varEmpl = ""
   Dim varEmpl2
   varEmpl2 = ""
    If OptEmpleado Then
        varEmpl = "where emp_nom= " & txtEmpleado & " "
        varEmpl2 = " and e.cveempleado= " & txtEmpleado & ""
    End If
    
    'origen de los datos, con la union o con la vista simple
    If RSCONFIG!tamañofijopapeleta Then
        origen = "vwnominafijaunida"
        Dim rstamper As ADODB.Recordset
        Dim rstamded As ADODB.Recordset
        Set rstamper = New ADODB.Recordset
        Set rstamded = New ADODB.Recordset
        rstamper.Open "Select max(cantidad) as c from vwcantidadconceptospercepcion", de.cn, adOpenKeyset, adLockReadOnly
        If rstamper.RecordCount > 0 Then
            pr = rstamper!c
        Else
            pr = 0
        End If
        rstamded.Open "Select max(cantidad) as c from vwcantidadconceptosdeduccion", de.cn, adOpenKeyset, adLockReadOnly
        If rstamded.RecordCount > 0 Then
            Dc = rstamded!c
        Else
            Dc = 0
        End If
        rstamper.Close
        rstamded.Close
        If pr > Dc Then
            tamaño = pr
        Else
            tamaño = Dc
        End If
        
    End If
    If RSCONFIG!tamañovariablepapeleta Then
        origen = "vwnominavariable"
        tamaño = 0
    End If
        
    Dim varFis
    If Trim(txtSem) = "" Then MsgBox "Ingrese el numero de periodo o semana", vbExclamation: Exit Sub
    If OptEmpleado Then
        Check1.Value = 1
    
    End If
    If Check1.Value = 0 Then
        If Trim(txtDep) = "" Then
            MsgBox "Ingrese la clave del departamento", vbExclamation: Exit Sub
        Else
            If lblCor = "" Then
                rsDepartamentos.MoveFirst
                rsDepartamentos.Find " cveDepartamento = " & txtDep & ""
                If rsDepartamentos.EOF Then
                   lblCor.Caption = "No Exis"
                   MsgBox "No Existe este departamento", vbCritical
                   Exit Sub
                Else
                   lblCor.Caption = rsDepartamentos!Departamento
                End If
            End If
        End If
    End If
    Dim FiltroFis
    FiltroFis = ""
   If chkFiscal.Visible Then
    If chkFiscal.Value = 1 Then
        FiltroFis = "and con.fiscal=1"
    End If
   End If
   Dim rscantidadC As ADODB.Recordset
   Set rscantidadC = New ADODB.Recordset
   rscantidadC.Open "select max(cantidad)as cant from vwCantidadconceptos", de.cn, adOpenKeyset, adLockReadOnly
   Dim cantC
   cantC = rscantidadC!cant
   rscantidadC.Close
    If OptNormal Then
        If Check1 Then
            'primero creo la tabla temporal
            
            de.cn.Execute "CREATE TABLE #nominafija([Emp_Nom] [int] NULL, [Con_Nom] [int] NULL, [Fij_Nom] [tinyint] NULL, [Per_Nom] [float] NULL,[Ded_Nom] [float] NULL,[CveEmpleado] [int] NOT NULL,[Empleado] [varchar](250) NULL,[Departamento] [varchar](50) NULL,[Num_Con] [int] NOT NULL,[Des_Con] [varchar](50) NULL,[Fijo] [smallint] NULL,[Reservado] [smallint] NULL,[Efecto] [varchar](5) NULL, [Habilitado] [tinyint] NULL,[Interes] [smallint] NULL,[Conint] [int] NULL,[Orden] [smallint] NULL,[Esint] [smallint] NULL,[Fiscal] [smallint] NULL)"
            Dim rsbusemp As ADODB.Recordset
            Set rsbusemp = New ADODB.Recordset
            rsbusemp.Open "Select distinct emp_nom from nomina " & varEmpl & " ", de.cn, adOpenKeyset, adLockReadOnly
            Dim c
            For c = 1 To rsbusemp.RecordCount
                de.cn.Execute "insert into #nominafija select top(" & cantC & ") * from " & origen & " where emp_nom=" & rsbusemp!emp_nom & "   order by departamento,cveEmpleado,con_nom"
                rsbusemp.MoveNext
            Next c
            var = "select nf.*, e.nombre as patron,e.calle,e.numint,e.colonia,e.registropatronal,e.rfc,e.numext,ep.rfc as rfcemp,ep.NumIMSS,case when ep.estatus='I' then ep.fingreso else ep.freingreso end as fingreso from #nominafija as nf cross join empresa as e inner join empleados ep on ep.cveempleado=nf.emp_nom order by departamento,cveEmpleado,con_nom"
            
            varFis = "Select  e.cveEmpleado, e.empleado, d.cveDepartamento, con.Num_Con,con.Des_Con, n.Per_Nom,n.Ded_Nom,( n.Per_Nom-n.Ded_Nom) as net_nom, " & _
                    "str( n.Per_Nom)as perL ,str(n.Ded_Nom) as dedL,str( n.Per_Nom-n.Ded_Nom) as netL " & _
                    "from nomina n inner join empleados e on n.emp_nom = e.cveEmpleado " & _
                    "inner join deptosnom d on e.departamento = d.cveDepartamento " & _
                    "inner join conceptos con on n.con_nom = con.num_con " & _
                    "where e.estatus <> 'B' " & FiltroFis & " " & varEmpl2 & " order by e.departamento, e.cveEmpleado, con.num_con"
         Else
                                
            de.cn.Execute "CREATE TABLE #nominafija([Emp_Nom] [int] NULL, [Con_Nom] [int] NULL, [Fij_Nom] [tinyint] NULL, [Per_Nom] [float] NULL,[Ded_Nom] [float] NULL,[CveEmpleado] [int] NOT NULL,[Empleado] [varchar](250) NULL,[Departamento] [varchar](50) NULL,[Num_Con] [int] NOT NULL,[Des_Con] [varchar](50) NULL,[Fijo] [smallint] NULL,[Reservado] [smallint] NULL,[Efecto] [varchar](5) NULL, [Habilitado] [tinyint] NULL,[Interes] [smallint] NULL,[Conint] [int] NULL,[Orden] [smallint] NULL,[Esint] [smallint] NULL,[Fiscal] [smallint] NULL)"
            Dim rsbusemp2 As ADODB.Recordset
            Set rsbusemp2 = New ADODB.Recordset
            rsbusemp2.Open "Select distinct emp_nom from nomina " & varEmpl & " ", de.cn, adOpenKeyset, adLockReadOnly
            Dim C2
            For C2 = 1 To rsbusemp2.RecordCount
                de.cn.Execute "insert into #nominafija select top(" & cantC & ") * from " & origen & " where Departamento = '" & lblCor & "' and emp_nom=" & rsbusemp2!emp_nom & "   order by departamento,cveEmpleado,con_nom"
                rsbusemp2.MoveNext
            Next C2
            var = "select nf.*, e.nombre as patron,e.calle,e.numint,e.colonia,e.registropatronal,e.rfc,e.numext,ep.rfc as rfcemp,ep.NumIMSS,case when ep.estatus='I' then ep.fingreso else ep.freingreso end as fingreso from #nominafija as nf cross join empresa as e inner join empleados ep on ep.cveempleado=nf.emp_nom order by departamento,cveEmpleado,con_nom"
              Dim rst As ADODB.Recordset
              Set rst = New ADODB.Recordset
              rst.Open "select * from #nominafija", de.cn, adOpenKeyset, adLockPessimistic
            varFis = "Select  e.cveEmpleado, e.empleado, d.cveDepartamento, con.Num_Con,con.Des_Con, n.Per_Nom,n.Ded_Nom,( n.Per_Nom-n.Ded_Nom) as net_nom, " & _
                    "str( n.Per_Nom)as perL ,str(n.Ded_Nom) as dedL,str( n.Per_Nom-n.Ded_Nom) as netL " & _
                    "from nomina n inner join empleados e on n.emp_nom = e.cveEmpleado " & _
                    "inner join deptosnom d on e.departamento = d.cveDepartamento " & _
                    "inner join conceptos con on n.con_nom = con.num_con " & _
                    "where d.cveDepartamento = " & Val(txtDep) & " and e.estatus <> 'B' " & FiltroFis & " order by e.departamento, e.cveEmpleado, con.num_con"
        End If
    Else
        If Check1 Then
            var = "Select n.*, e.cveEmpleado, e.empleado, d.departamento, con.* , emp.nombre as patron,emp.calle,emp.numint,emp.numext,emp.colonia,emp.registropatronal,emp.rfc,e.rfc as rfcemp,e.numimss,case when e.estatus='I' then e.fingreso else e.freingreso end as fingreso from nominaespecial n cross join empresa as emp inner join empleados e on n.emp_nom = e.cveEmpleado " & _
                                "inner join deptosnom d on e.departamento = d.cveDepartamento " & _
                                "inner join conceptos con on n.con_nom = con.num_con " & _
                                " where e.estatus <> 'B' " & FiltroFis & " " & varEmpl2 & " order by e.departamento, e.cveEmpleado, con.num_con"
                                
            varFis = "Select  e.cveEmpleado, e.empleado, d.cveDepartamento, con.Num_Con,con.Des_Con, n.Per_Nom,n.Ded_Nom,( n.Per_Nom-n.Ded_Nom) as net_nom, " & _
                    "str( n.Per_Nom)as perL ,str(n.Ded_Nom) as dedL,str( n.Per_Nom-n.Ded_Nom) as netL " & _
                    "from nominaespecial n inner join empleados e on n.emp_nom = e.cveEmpleado " & _
                    "inner join deptosnom d on e.departamento = d.cveDepartamento " & _
                    "inner join conceptos con on n.con_nom = con.num_con " & _
                    "where e.estatus <> 'B' " & FiltroFis & " " & varEmpl2 & " order by e.departamento, e.cveEmpleado, con.num_con"
            
         Else
            var = "Select n.*, e.cveEmpleado, e.empleado, d.departamento, con.*, emp.nombre as patron,emp.calle,emp.numint,emp.numext,emp.colonia,emp.registropatronal,emp.rfc,e.rfc as rfcemp,e.numimss,case when e.estatus='I' then e.fingreso else e.freingreso end as fingreso from nominaespecial n cross join empresa as emp inner join empleados e on n.emp_nom = e.cveEmpleado " & _
                                "inner join deptosnom d on e.departamento = d.cveDepartamento " & _
                                "inner join conceptos con on n.con_nom = con.num_con " & _
                                " where d.cveDepartamento = " & Val(txtDep) & " and e.estatus <> 'B' " & FiltroFis & " order by e.departamento, e.cveEmpleado, con.num_con"
                                
            varFis = "Select  e.cveEmpleado, e.empleado, d.cveDepartamento, con.Num_Con,con.Des_Con, n.Per_Nom,n.Ded_Nom,( n.Per_Nom-n.Ded_Nom) as net_nom, " & _
                    "str( n.Per_Nom)as perL ,str(n.Ded_Nom) as dedL,str( n.Per_Nom-n.Ded_Nom) as netL " & _
                    "from nominaespecial n inner join empleados e on n.emp_nom = e.cveEmpleado " & _
                    "inner join deptosnom d on e.departamento = d.cveDepartamento " & _
                    "inner join conceptos con on n.con_nom = con.num_con " & _
                    "where d.cveDepartamento = " & Val(txtDep) & " and e.estatus <> 'B' " & FiltroFis & " order by e.departamento, e.cveEmpleado, con.num_con"
        End If
    
    End If
    rsar.Open var, de.cn, adOpenStatic, adLockReadOnly
    If rsar.RecordCount = 0 Then
'    Dim rsnf As ADODB.Recordset
'    Set rsnf = New ADODB.Recordset
'    rsnf.Open "select * from #nominafija", de.cn, adOpenKeyset, adLockPessimistic
        de.cn.Execute "drop table #nominafija"
        MsgBox "No hay registros en este departamento", vbInformation
        
        Exit Sub
    End If
    If chkFiscal.Visible And chkFiscal.Value = 1 Then
'        arPapeletaFis.ado.ConnectionString = de.cn.ConnectionString
'        arPapeletaFis.ado.Source = var
'        'arPapeletaFis.Field3 = txtSem
'        'arPapeletaFis.Field4 = dtpDel.Value
'        'arPapeletaFis.Field5 = dtpAl.Value
'        arPapeletaFis.Show
        de.cn.Execute "delete from sobres"
        de.cn.Execute " insert into sobres " & varFis & ""
        
        
        Dim RSPRU As ADODB.Recordset
        Set RSPRU = New ADODB.Recordset
       
        
        RSPRU.Open "select count(emp_sobr) AS CANT, Emp_Sobr,Nom_Sobr,dep_sobr from sobres group by Emp_Sobr, Nom_Sobr,dep_sobr", de.cn, adOpenKeyset, adLockOptimistic
        Dim cc, ins, ci
        
        For cc = 1 To RSPRU.RecordCount
            ins = 9 - RSPRU!cant
            For ci = 1 To ins
                de.cn.Execute " insert into sobres values(" & RSPRU!emp_sobr & ", '" & RSPRU!nom_sobr & "', " & RSPRU!dep_sobr & ", 9999,'', 0,0,0,'' ,'','') "
            Next ci
            RSPRU.MoveNext
        Next cc
        'Papel Nomina Sobre Alto 10.17  ancho 33
        'Recordar que la cadena de conexion para este tipo de reportes debe contener msShape
        
        de.rscmSobres_Grouping.Close
        de.Commands.Item("cmSobres_Grouping").CommandText = "SHAPE {SELECT * FROM SOBRES order by nom_sobr,con_sobr}  AS cmSobres COMPUTE cmSobres BY 'Emp_Sobr','Nom_Sobr'"
        
        de.cmSobres_Grouping
        
        'drNominr02.DataMember = "cmSobres_Grouping"
        'de.rscmSobres_Grouping.Open
        drNominr02.Sections("cmsobres_grouping_HEADER").Controls("lblSEM").Caption = frmNominr02.txtSem.Text
        drNominr02.Sections("cmsobres_grouping_HEADER").Controls("lbldep").Caption = frmNominr02.lblCor.Caption
        drNominr02.Sections("cmsobres_grouping_HEADER").Controls("lblSEM2").Caption = frmNominr02.txtSem.Text
        drNominr02.Sections("cmsobres_grouping_HEADER").Controls("lbldep2").Caption = frmNominr02.lblCor.Caption
        drNominr02.Sections("cmsobres_grouping_HEADER").Controls("fecha").Caption = frmNominr02.dtpAl.Value

'        drNominr02.Sections("cmSobres_Grouping_Header").Controls("Texto1").DataMember = "cmSobres_Grouping"
'        drNominr02.Sections("cmSobres_Grouping_Header").Controls("txtNom_Sobr").DataMember = "cmSobres_Grouping"
'
        
'        drNominr02.Sections("cmSobres_Detail").Controls("txtCon_Sobr").DataMember = "cmSobres_Grouping"
'        drNominr02.Sections("cmSobres_Detail").Controls("txtDes_Sobr").DataMember = "cmSobres_Grouping"
'        drNominr02.Sections("cmSobres_Detail").Controls("txtPer_Sobr").DataMember = "cmSobres_Grouping"
'        drNominr02.Sections("cmSobres_Detail").Controls("txtDed_Sobr").DataMember = "cmSobres_Grouping"
'        drNominr02.Sections("cmSobres_Detail").Controls("Texto3").DataMember = "cmSobres_Grouping"
'        drNominr02.Sections("cmSobres_Detail").Controls("Texto4").DataMember = "cmSobres_Grouping"
'        drNominr02.Sections("cmSobres_Detail").Controls("Texto5").DataMember = "cmSobres_Grouping"
'        drNominr02.Sections("cmSobres_Detail").Controls("txtNet_Sobr").DataMember = "cmSobres_Grouping"
'
'        drNominr02.Sections("cmSobres_Grouping_Footer").Controls("Funcion1").DataMember = "cmSobres_Grouping"
'        drNominr02.Sections("cmSobres_Grouping_Footer").Controls("Funcion2").DataMember = "cmSobres_Grouping"
'        drNominr02.Sections("cmSobres_Grouping_Footer").Controls("Funcion3").DataMember = "cmSobres_Grouping"
'        drNominr02.Sections("cmSobres_Grouping_Footer").Controls("Funcion4").DataMember = "cmSobres_Grouping"
'        drNominr02.Sections("cmSobres_Grouping_Footer").Controls("Funcion5").DataMember = "cmSobres_Grouping"
'
        
        'drNominr02.Refresh
      
   
        
        
                
        drNominr02.Sections("cmsobres_grouping_FOOTER").Controls("dtpDel").Caption = frmNominr02.dtpDel.Value
        drNominr02.Sections("cmsobres_grouping_FOOTER").Controls("dtpal").Caption = frmNominr02.dtpAl.Value
        drNominr02.Show
        
        
    
    Else
        If RSCONFIG!formato2nomina Then
            If OptEspecial Then
                arPapeleta.ado.ConnectionString = de.cn.ConnectionString
                arPapeleta.ado.Source = var
                arPapeleta.ado.Recordset = rsar
                arPapeleta.Field3 = txtSem
                arPapeleta.Field4 = dtpDel.Value
                arPapeleta.Field5 = dtpAl.Value
                
                arPapeleta.Show

            
            Else
                arPapeletaColumnas.ado.ConnectionString = de.cn.ConnectionString
                arPapeletaColumnas.ado.Source = var
                arPapeletaColumnas.ado.Recordset = rsar
                arPapeletaColumnas.Field3 = txtSem
                arPapeletaColumnas.Field4 = dtpDel.Value
                arPapeletaColumnas.Field5 = dtpAl.Value
                arPapeletaColumnas.GroupHeader1.Height = arPapeletaColumnas.GroupHeader1.Height + (283 * tamaño)
                arPapeletaColumnas.Show
            End If
        End If
        If RSCONFIG!formato3nomina Then
            If OptEspecial Then
                arPapeleta.ado.ConnectionString = de.cn.ConnectionString
                arPapeleta.ado.Source = var
                arPapeleta.ado.Recordset = rsar
                arPapeleta.Field3 = txtSem
                arPapeleta.Field4 = dtpDel.Value
                arPapeleta.Field5 = dtpAl.Value
                
                arPapeleta.Show

            
            Else
                arPapeletaColumnasAmpliado.ado.ConnectionString = de.cn.ConnectionString
                arPapeletaColumnasAmpliado.ado.Source = var
                arPapeletaColumnasAmpliado.ado.Recordset = rsar
                arPapeletaColumnasAmpliado.Field3 = txtSem
                arPapeletaColumnasAmpliado.Field4 = dtpDel.Value
                arPapeletaColumnasAmpliado.Field5 = dtpAl.Value
                arPapeletaColumnasAmpliado.GroupHeader1.Height = arPapeletaColumnas.GroupHeader1.Height + (283 * tamaño)
                arPapeletaColumnasAmpliado.lblFecha = ciudad + " a " + FormatDateTime(dtpRecibo.Value, vbLongDate)
                arPapeletaColumnasAmpliado.Show
            End If
        End If
        If RSCONFIG!formato4nomina Then
            If OptEspecial Then
'                arPapeleta.ado.ConnectionString = de.cn.ConnectionString
'                arPapeleta.ado.Source = var
'                arPapeleta.ado.Recordset = rsar
'                arPapeleta.Field3 = txtSem
'                arPapeleta.Field4 = dtpDel.Value
'                arPapeleta.Field5 = dtpAl.Value
'
'                arPapeleta.Show
                arPapeletaColumnasPleca.ado.ConnectionString = de.cn.ConnectionString
                arPapeletaColumnasPleca.ado.Source = var
                arPapeletaColumnasPleca.ado.Recordset = rsar
                arPapeletaColumnasPleca.Field32 = txtSem
                arPapeletaColumnasPleca.Field31 = dtpDel.Value
                arPapeletaColumnasPleca.Field30 = dtpAl.Value
                arPapeletaColumnasPleca.GroupHeader1.Height = arPapeletaColumnas.GroupHeader1.Height + (283 * tamaño)
                'arPapeletaColumnasPleca.lblFecha = ciudad + " a " + FormatDateTime(dtpRecibo.Value, vbLongDate)
                arPapeletaColumnasPleca.Show
            
            Else
                arPapeletaColumnasPleca.ado.ConnectionString = de.cn.ConnectionString
                arPapeletaColumnasPleca.ado.Source = var
                arPapeletaColumnasPleca.ado.Recordset = rsar
                arPapeletaColumnasPleca.Field32 = txtSem
                arPapeletaColumnasPleca.Field31 = dtpDel.Value
                arPapeletaColumnasPleca.Field30 = dtpAl.Value
                arPapeletaColumnasPleca.GroupHeader1.Height = arPapeletaColumnas.GroupHeader1.Height + (283 * tamaño)
                'arPapeletaColumnasPleca.lblFecha = ciudad + " a " + FormatDateTime(dtpRecibo.Value, vbLongDate)
                arPapeletaColumnasPleca.Show
            End If
        End If
        
        If RSCONFIG!formato1nomina Then
            arPapeleta.ado.ConnectionString = de.cn.ConnectionString
            arPapeleta.ado.Source = var
            arPapeleta.ado.Recordset = rsar
            arPapeleta.Field3 = txtSem
            arPapeleta.Field4 = dtpDel.Value
            arPapeleta.Field5 = dtpAl.Value
            
            arPapeleta.Show
        
        
        End If
        de.cn.Execute "drop table #nominafija"
    End If
   ' RSCONFIG.Close
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub
Public Sub GrabaRegs()
    Dim Cont
    Dim Num, Dif
    Dim Emp, Nom, Dep, Con, Des, per, ded, Net
    Dim PerL As String
    Dim DedL As String
    Dim Netl As String
    Dim Sal As Double
    Dim Tareas As Double
    Dim Precio As Double
    
    '---inicia proceso de copiar consulta vwnomina2 a tabla de Sobres --------
    de.cn.Execute "delete sobres"
    If rsvwNomina2.RecordCount > 0 Then
       With rsvwNomina2
           .MoveFirst
           Do While Not .EOF
             If !per_nom <> 0 Or !ded_nom <> 0 Then
               If !Departamento = txtDep Then
    ' PARA UTILIDADES And !con_nom = 4
                 Emp = !emp_nom
                 Nom = !empleado
                 Dep = !Departamento
                 Con = !con_nom
                 Des = !Des_Con
                 per = !per_nom
                 ded = !ded_nom
                 Net = !Neto
'                 If IsNull(!Tareas) = False Then Tareas = !Tareas Else Tareas = 0
'                 If IsNull(!Precio) = False Then Precio = !Precio Else Precio = 0
                 
'                 If IsNull(!sal_pres) = True Then
'                    Sal = 0
'                 Else
'                    Sal = !sal_pres
'                 End If
    
                 If !per_nom = 0 Then
                    PerL = " "
                 Else
                    PerL = Format(!per_nom, "##,##0.00")
                 End If
                 If !ded_nom = 0 Then
                    DedL = " "
                 Else
                    DedL = Format(!ded_nom, "##,##0.00")
                 End If
                 If !Neto = 0 Then
                    Netl = " "
                 Else
                    Netl = Format(!Neto, "##,##0.00")
                 End If
                 Campos = "" & Emp & ",'" & Nom & "'," & Dep & "," & Con & ",'" & Des & "'," & per & "," & ded & "," & Net & ",'" & PerL & "','" & DedL & "','" & Netl & "'"
                 de.cn.Execute "Insert into sobres Values (" & Campos & ")"
               End If
             End If
              .MoveNext
           Loop
       End With
       rsSobres.Requery
    '--- inicia proceso de agregar registros en blanco hasta llegar a 9 por sobre
    rsgeneral.Requery
    If rsgeneral.RecordCount > 0 Then
       With rsgeneral
          .Requery
          .MoveFirst
          Do While Not .EOF
              Num = !emp_sobr
              rsSobres.Filter = adFilterNone
              rsSobres.Filter = "emp_sobr = " & Num & ""
              rsSobres.MoveFirst
              Emp = rsSobres!emp_sobr
              Nom = rsSobres!nom_sobr
              Dep = rsSobres!dep_sobr
'              Tareas = rsSobres!Tareas
'              Precio = rsSobres!Precio
    
              Con = 99
              Des = " "
              per = 0
              ded = 0
              PerL = " "
              DedL = " "
              Netl = " "
              Net = 0
              'Sal = rsSobres!sal_pres
              'Cont = rsSobres.RecordCount
              Dif = 9 - Cont
              For x = 1 To Dif
                 Campos = "" & Emp & ",'" & Nom & "'," & Dep & "," & Con & ",'" & Des & "'," & per & "," & ded & "," & Net & ",'" & PerL & "','" & DedL & "','" & Netl & "'"
                 de.cn.Execute "Insert into sobres Values (" & Campos & ")"
              Next
              .MoveNext
          Loop
       End With
    End If
    End If
End Sub

Private Sub cmdSalir_Click()
    Unload frmNominr02
End Sub

Private Sub dtpDel_Change()
dtpAl = dtpDel + 6
End Sub

Private Sub Form_Load()
    On Error GoTo error
     Dim rsciudad As ADODB.Recordset
     Set rsciudad = New ADODB.Recordset
     rsciudad.Open "select ciudad from ciudades where cveciudad =(select ciudad from empresa)", de.cn, adOpenKeyset, adLockPessimistic
     ciudad = rsciudad!ciudad
     rsciudad.Close
     
     
    Set RSCONFIG = New ADODB.Recordset
    RSCONFIG.Open "select * from configuraciones", de.cn, adOpenKeyset, adLockReadOnly
    If RSCONFIG.RecordCount = 0 Then
        MsgBox "NO TIENE CONFIGURACIONES DEL SISTEMA ASIGANDAS. REVISE!!!", vbInformation, "REVISE"
        Exit Sub
    End If
    If IsNull(RSCONFIG!mostrarsaldosformato1nom) Then varMostrarSaldosFormato1 = 0 Else varMostrarSaldosFormato1 = RSCONFIG!mostrarsaldosformato1nom
    
    If IsNull(RSCONFIG!LeyendaNOmina) Then LeyendaNominaNormal = "" Else LeyendaNominaNormal = RSCONFIG!LeyendaNOmina
    If IsNull(RSCONFIG!LeyendaNominaEspecial) Then LeyendaNominaEspecial = "" Else LeyendaNominaEspecial = RSCONFIG!LeyendaNominaEspecial
    LeyendaNOmina = LeyendaNominaNormal
    Set rsvwNomina2 = New ADODB.Recordset
    rsvwNomina2.Open "select * from vwnomina2 order by emp_nom", de.cn, adOpenKeyset, adLockReadOnly
    Set rsSobres = New ADODB.Recordset
    rsSobres.Open "select * from sobres order by emp_sobr", de.cn, adOpenKeyset, adLockPessimistic
    Set rsDepartamentos = New ADODB.Recordset
    rsDepartamentos.Open "select * from deptosNom order by cveDepartamento", de.cn, adOpenKeyset, adLockPessimistic
    Set rsgeneral = New ADODB.Recordset
    rsgeneral.Open "select distinct Emp_sobr from sobres order by Emp_sobr", de.cn, adOpenKeyset, adLockPessimistic
    Set verificaRecibos = New ADODB.Recordset
    verificaRecibos.Open "Select * from generales", de.cn, adOpenKeyset, adLockPessimistic
    If verificaRecibos!recibosnominafiscales = 1 Then
        chkFiscal.Visible = True
    Else
        chkFiscal.Visible = False
    End If
    'Set rsvales = New ADODB.Recordset
    'rsvales.Open "select * from vales order by Emp_vale, sem_vale", de.cn, adOpenKeyset, adLockPessimistic
    'Set rsValesHistorico = New ADODB.Recordset
    'rsValesHistorico.Open "select * from valeshistorico order by Emp_vale, sem_vale", de.cn, adOpenKeyset, adLockPessimistic
    dtpDel = Date
    dtpAl = dtpDel.Value + 6
    dtpRecibo = Date
    If RSCONFIG!formato3nomina = True Then
        Label6.Visible = True
        dtpRecibo.Visible = True
    Else
        Label6.Visible = False
        dtpRecibo.Visible = False
    End If
    If RSCONFIG!formato4nomina = True Then
        Formato4Nom = True
    Else
        Formato4Nom = False
    End If
    ' revisa que no haya vales duplicados
'    MsgBox "De click en Aceptar para comenzar una verificación de vales duplicados...", vbOKOnly, "Espere un Momento..."
'
'    'rsvales.Requery
'    If rsvales.RecordCount > 0 Then
'        '  lblEspere.Visible = True
'        If rsvales.RecordCount = 0 Then
'            MsgBox "No existen Registros", vbCritical, "Vales"
'            Exit Sub
'        End If
'
'        rsValesHistorico.Filter = adFilterNone
'        rsValesHistorico.Requery
'        rsValesHistorico.MoveFirst
'
'        rsvales.MoveFirst
'
'        Do While Not rsvales.EOF
'            rsValesHistorico.Filter = "lot_vale = " & rsvales!lot_vale & " and fra_vale = " & rsvales!fra_vale & ""
'            If rsValesHistorico.RecordCount > 0 Then
'                MsgBox "EL LOTE " & rsvales!lot_vale & " FRACCION " & rsvales!fra_vale & " COBRADA POR EL EMPLEADO NUM." & rsvales!emp_vale & " YA LA COBRÓ EL NUM." & rsValesHistorico!emp_vale & " EN LA SEMANA:" & rsValesHistorico!SEM_VALE, vbCritical, "No Puede Imprimir Sobres!!"
'                cmdimprime.Enabled = False
'                Exit Sub
'            End If
'            rsvales.MoveNext
'        Loop
'    End If
    Exit Sub
'
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub dtpdel_KeyPress(KeyAscii As Integer)
    Dim intNumero As Integer
    Select Case KeyAscii
        Case 13
        cmdImprime.SetFocus
        Case 27
            Unload Me
    End Select
End Sub



Private Sub OptDepartamento_Click()
Frame2.Visible = True
Frame4.Visible = False
Check1.Value = 0

End Sub

Private Sub OptEmpleado_Click()
Frame2.Visible = False
Frame4.Visible = True
txtEmpleado = ""
lblEmpleado = ""

End Sub

Private Sub OptEspecial_Click()
'txtTitulo.Enabled = True
If Formato4Nom Then
    txtLeyendaEspecial.Visible = True
    Label9.Visible = True
    btnGuardar.Visible = True
    LeyendaNOmina = LeyendaNominaEspecial
    txtLeyendaEspecial = LeyendaNominaEspecial
End If

End Sub

Private Sub OptNormal_Click()
txtLeyendaEspecial.Visible = False
Label9.Visible = False
btnGuardar.Visible = False
LeyendaNOmina = LeyendaNominaNormal
End Sub

Private Sub txtDep_Change()
lblCor = ""
End Sub


Private Sub txtEmpleado_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 And Trim(txtEmpleado) = "" Then
        varAyudaCatalogo = "Empleados"
        frmAyudaCatalogos.Show 1
        txtEmpleado = varcveAyuda
        lblEmpleado = varDescAyuda
        Exit Sub
    End If
    If KeyAscii = 13 And Trim(txtEmpleado) <> "" Then
        txtempleado_Validate True
        Exit Sub
    End If
    ValidaSoloEntero KeyAscii
End Sub

Private Sub txtempleado_Validate(Cancel As Boolean)
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    rs.Open "Select empleado from empleados where cveEmpleado = " & txtEmpleado, de.cn, adOpenStatic, adLockReadOnly
    If rs.RecordCount = 0 Then MsgBox "El empleado con la clave ingresada no existe", vbExclamation: txtEmpleado = "": Exit Sub
    lblEmpleado = rs!empleado
    
End Sub

Private Sub txtsem_KeyPress(KeyAscii As Integer)
    Dim intNumero As Integer
    Select Case KeyAscii
        Case 8
            Exit Sub
        Case 13
           txtDep.SetFocus
        Case 27
            Unload Me
        Case Is < Asc("0"), Is > Asc("9")
            MsgBox "El valor debe ser numerico", vbCritical, "nomina"
            KeyAscii = 0
        
    End Select
End Sub

Private Sub txtdep_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    Dim intNumero As Integer
    Select Case KeyAscii
        Case 8
            Exit Sub
        Case 13
        If Trim(txtDep.Text) = "" Then
           MsgBox "Debe Capturar un Departamento"
           Exit Sub
        End If
        
        rsDepartamentos.MoveFirst
        rsDepartamentos.Find " cveDepartamento = " & txtDep & ""
        If rsDepartamentos.EOF Then
           lblCor.Caption = "No Exis"
           MsgBox "No Existe este departamento", vbCritical
           Exit Sub
        Else
           lblCor.Caption = rsDepartamentos!Departamento
        End If
        dtpDel.SetFocus
        Case 27
            Unload Me
        Case Is < Asc("0"), Is > Asc("9")
            MsgBox "El valor debe ser numerico", vbCritical, "nomina"
            KeyAscii = 0
    End Select
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub
