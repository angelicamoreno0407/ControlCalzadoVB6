VERSION 5.00
Object = "{F856EC8B-F03C-4515-BDC6-64CBD617566A}#8.0#0"; "fpSPR80.OCX"
Begin VB.Form frmnominr07 
   BackColor       =   &H8000000D&
   Caption         =   "Reporte p/Asistencia"
   ClientHeight    =   7170
   ClientLeft      =   60
   ClientTop       =   375
   ClientWidth     =   8865
   LinkTopic       =   "Form1"
   ScaleHeight     =   7170
   ScaleWidth      =   8865
   StartUpPosition =   3  'Windows Default
   Begin FPSpreadADO.fpSpread sprDep 
      Height          =   3240
      Left            =   600
      TabIndex        =   28
      Top             =   3675
      Visible         =   0   'False
      Width           =   7065
      _Version        =   524288
      _ExtentX        =   12462
      _ExtentY        =   5715
      _StockProps     =   64
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      MaxCols         =   3
      MaxRows         =   1
      SpreadDesigner  =   "frmnominr07.frx":0000
   End
   Begin VB.CommandButton Command1 
      BackColor       =   &H00C0FFFF&
      Caption         =   "&Imprimir"
      CausesValidation=   0   'False
      Height          =   615
      Left            =   525
      Picture         =   "frmnominr07.frx":04EE
      Style           =   1  'Graphical
      TabIndex        =   27
      ToolTipText     =   "Imprimir"
      Top             =   1500
      Width           =   1095
   End
   Begin VB.CheckBox Check20 
      Caption         =   "20"
      Height          =   495
      Left            =   9870
      TabIndex        =   26
      Top             =   2430
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.CheckBox Check19 
      Caption         =   "19"
      Height          =   495
      Left            =   9870
      TabIndex        =   25
      Top             =   2070
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.CheckBox Check18 
      Caption         =   "18"
      Height          =   495
      Left            =   9870
      TabIndex        =   24
      Top             =   1710
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.CheckBox Check17 
      Caption         =   "17"
      Height          =   495
      Left            =   9870
      TabIndex        =   23
      Top             =   1350
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.CheckBox Check16 
      Caption         =   "16"
      Height          =   495
      Left            =   9870
      TabIndex        =   22
      Top             =   990
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.CheckBox Check15 
      Caption         =   "15"
      Height          =   495
      Left            =   9150
      TabIndex        =   21
      Top             =   2430
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.CheckBox Check14 
      Caption         =   "14"
      Height          =   495
      Left            =   9150
      TabIndex        =   20
      Top             =   2070
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.CheckBox Check13 
      Caption         =   "13"
      Height          =   495
      Left            =   9150
      TabIndex        =   19
      Top             =   1710
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.CheckBox Check12 
      Caption         =   "12"
      Height          =   495
      Left            =   9150
      TabIndex        =   18
      Top             =   1350
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.CheckBox Check11 
      Caption         =   "11"
      Height          =   495
      Left            =   9150
      TabIndex        =   17
      Top             =   990
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.CheckBox Check10 
      Caption         =   "10"
      Height          =   495
      Left            =   8430
      TabIndex        =   16
      Top             =   2430
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.CheckBox Check9 
      Caption         =   "9"
      Height          =   495
      Left            =   8430
      TabIndex        =   15
      Top             =   2070
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.CheckBox Check8 
      Caption         =   "8"
      Height          =   495
      Left            =   8430
      TabIndex        =   14
      Top             =   1710
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.CheckBox Check7 
      Caption         =   "7"
      Height          =   495
      Left            =   8430
      TabIndex        =   13
      Top             =   1350
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.CheckBox Check6 
      Caption         =   "6"
      Height          =   495
      Left            =   8430
      TabIndex        =   12
      Top             =   990
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.CheckBox Check5 
      Caption         =   "5"
      Height          =   495
      Left            =   7710
      TabIndex        =   11
      Top             =   2430
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.CheckBox Check4 
      Caption         =   "4"
      Height          =   495
      Left            =   7710
      TabIndex        =   10
      Top             =   2070
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.CheckBox Check3 
      Caption         =   "3"
      Height          =   495
      Left            =   7710
      TabIndex        =   9
      Top             =   1710
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.CheckBox Check2 
      Caption         =   "2"
      Height          =   495
      Left            =   7710
      TabIndex        =   8
      Top             =   1350
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.CheckBox Check1 
      Caption         =   "1"
      Height          =   495
      Left            =   7710
      TabIndex        =   7
      Top             =   990
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.OptionButton optTodos 
      BackColor       =   &H8000000D&
      Caption         =   "Todos"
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
      Height          =   375
      Left            =   645
      TabIndex        =   6
      Top             =   2445
      Value           =   -1  'True
      Width           =   1125
   End
   Begin VB.OptionButton OptAlgunos 
      BackColor       =   &H8000000D&
      Caption         =   "Algunos"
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
      Height          =   375
      Left            =   645
      TabIndex        =   5
      Top             =   2805
      Width           =   1095
   End
   Begin VB.CommandButton cmdimprime 
      BackColor       =   &H00C0FFFF&
      Caption         =   "&Imprimir"
      CausesValidation=   0   'False
      Height          =   615
      Left            =   8475
      Picture         =   "frmnominr07.frx":0638
      Style           =   1  'Graphical
      TabIndex        =   2
      ToolTipText     =   "Imprimir"
      Top             =   3000
      Visible         =   0   'False
      Width           =   1095
   End
   Begin VB.CommandButton cmdSalir 
      BackColor       =   &H00C0FFFF&
      Caption         =   "&Salir"
      CausesValidation=   0   'False
      Height          =   615
      Left            =   1800
      Picture         =   "frmnominr07.frx":0782
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   1500
      Width           =   1095
   End
   Begin VB.TextBox txtSem 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   1530
      MaxLength       =   2
      TabIndex        =   0
      Top             =   855
      Width           =   615
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      BackColor       =   &H0080FFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Lista de Asistencia"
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
      Left            =   480
      TabIndex        =   4
      Top             =   240
      Width           =   2415
   End
   Begin VB.Label Label2 
      BackColor       =   &H8000000D&
      Caption         =   "Semana No."
      ForeColor       =   &H8000000E&
      Height          =   255
      Left            =   330
      TabIndex        =   3
      Top             =   855
      Width           =   1215
   End
End
Attribute VB_Name = "frmnominr07"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'Dim Clave, Punto As String
'Dim alta As Boolean
'Dim book
'Dim Pun As Integer
'Dim Total(1 To 13) As Double
'Dim rsvwNomina2 As ADODB.Recordset
'Dim rsNomEspecial As ADODB.Recordset
'Dim rsDepartamentos As ADODB.Recordset
'
'Private Sub cmdimprime_Click()
''    De.rscmNomina_Grouping.Requery
'    GrabaRegistros
'    rsNomEspecial.Requery
'    de.rscmNomResum_Grouping.Requery
'    drNominr07.Sections("PAGEHEADER").Controls("lblSEM").Caption = frmnominr07.txtSem.Text
''    De.rscmNomina_Grouping.Requery
'    drNominr07.Show
'End Sub
'Public Sub GrabaRegistros()
'Dim Emp, Conc
'Dim Dep, depto, Num, NOM, Con1, Con2, Totper, Con51, Con52, Con53, Con54, Con55, Con56, Con57, Con58, Totded, TotNeto, Con1L, Con2L, Con51L, Con52L, Con53L, Con54L, Con55L, Con56L, Con57L, Con58L
'Dim ch1, ch2, ch3, ch4, ch5, ch6, ch7, ch8, ch9, ch10 As Integer
'Dim ch11, ch12, ch13, ch14, ch15, ch16, ch17, ch18, ch19, ch20 As Integer
'ch1 = 0
'ch2 = 0
'ch3 = 0
'ch4 = 0
'ch5 = 0
'ch6 = 0
'ch7 = 0
'ch8 = 0
'ch9 = 0
'ch10 = 0
'ch11 = 0
'ch12 = 0
'ch13 = 0
'ch14 = 0
'ch15 = 0
'ch16 = 0
'ch17 = 0
'ch18 = 0
'ch19 = 0
'ch20 = 0
'
'de.cn.Execute "delete  from nomespecial"
'
'If rsvwNomina2.RecordCount > 0 Then
'   If optTodos = True Then
'      rsvwNomina2.Filter = adFilterNone
'      rsvwNomina2.Requery
'   End If
'   If OptAlgunos = True Then
'      rsvwNomina2.Filter = adFilterNone
'      If Check1 = 1 Then ch1 = 1
'      If Check2 = 1 Then ch2 = 2
'      If Check3 = 1 Then ch3 = 3
'      If Check4 = 1 Then ch4 = 4
'      If Check5 = 1 Then ch5 = 5
'      If Check6 = 1 Then ch6 = 6
'      If Check7 = 1 Then ch7 = 7
'      If Check8 = 1 Then ch8 = 8
'      If Check9 = 1 Then ch9 = 9
'      If Check10 = 1 Then ch10 = 10
'      If Check11 = 1 Then ch11 = 11
'      If Check12 = 1 Then ch12 = 12
'      If Check13 = 1 Then ch13 = 13
'      If Check14 = 1 Then ch14 = 14
'      If Check15 = 1 Then ch15 = 15
'      If Check16 = 1 Then ch16 = 16
'      If Check17 = 1 Then ch17 = 17
'      If Check18 = 1 Then ch18 = 18
'      If Check19 = 1 Then ch19 = 19
'      If Check20 = 1 Then ch20 = 20
'
'      rsvwNomina2.Filter = "Dep_Emp = " & ch1 & " or dep_Emp = " & ch2 & " or dep_emp = " & ch3 & " or dep_emp = " & ch4 & " or dep_emp = " & ch5 & " or dep_emp = " & ch6 & " or dep_emp = " & ch7 & " or dep_emp = " & ch8 & " or dep_emp = " & ch9 & " or dep_emp = " & ch10 & " or dep_emp = " & ch11 & " or dep_emp = " & ch12 & " or dep_emp = " & ch13 & " or dep_emp = " & ch14 & " or dep_emp = " & ch15 & " or dep_emp = " & ch16 & " or dep_emp = " & ch17 & " or dep_emp = " & ch18 & " or dep_emp = " & ch19 & " or dep_emp = " & ch20 & ""
'      rsvwNomina2.Requery
'   End If
'
'   With rsvwNomina2
'     If .RecordCount = 0 Then Exit Sub
'       .MoveFirst
'       Con1 = 0
'       Con2 = 0
'       Totper = 0
'       Con51 = 0
'       Con52 = 0
'       Con53 = 0
'       Con54 = 0
'       Con55 = 0
'       Con56 = 0
'       Con57 = 0
'       Con58 = 0
'       Totded = 0
'       TotNeto = 0
'       ' campos de texto para que no ponga ceros en reporte
'       Con1L = " "
'       Con2L = " "
'       Con51L = " "
'       Con52L = " "
'       Con53L = " "
'       Con54L = " "
'       Con55L = " "
'       Con56L = " "
'       Con57L = " "
'       Con58L = " "
'       '-----------
'       Emp = !emp_nom
'       Dep = !departamento
'       If rsDepartamentos.RecordCount > 0 Then
'          rsDepartamentos.MoveFirst
'          rsDepartamentos.Find "cvedepartamento = " & Dep & ""
'          If rsDepartamentos.EOF Then
'             depto = "no existe"
'          Else
'             depto = rsDepartamentos!departamento
'          End If
'       End If
'       Num = !emp_nom
'       NOM = !empleado
'       Do While Not .EOF
'          If Emp = !emp_nom Then
'             If !con_nom < 50 Then
'                If !con_nom = 1 Then Con1 = !per_nom
'                If !con_nom = 2 Then Con2 = !per_nom
'            '    If !con_nom = 1 And Con1 <> 0 Then Con1L = Format(!per_nom, "##,##0.00")
'            '    If !con_nom = 2 And Con2 <> 0 Then Con2L = Format(!per_nom, "##,##0.00")
'             Else
'                If !con_nom = 51 Then Con51 = !ded_nom
'                If !con_nom = 52 Then Con52 = !ded_nom
'                If !con_nom = 53 Then Con53 = !ded_nom
'                If !con_nom = 54 Then Con54 = !ded_nom
'                If !con_nom = 55 Then Con55 = !ded_nom
'                If !con_nom = 56 Then Con56 = !ded_nom
'                If !con_nom = 57 Then Con57 = !ded_nom
'                If !con_nom = 58 Then Con58 = !ded_nom
'                If !con_nom = 51 And Con51 <> 0 Then Con51L = Format(!ded_nom, "##,##0.00")
'                If !con_nom = 52 And Con52 <> 0 Then Con52L = Format(!ded_nom, "##,##0.00")
'                If !con_nom = 53 And Con53 <> 0 Then Con53L = Format(!ded_nom, "##,##0.00")
'                If !con_nom = 54 And Con54 <> 0 Then Con54L = Format(!ded_nom, "##,##0.00")
'                If !con_nom = 55 And Con55 <> 0 Then Con55L = Format(!ded_nom, "##,##0.00")
'                If !con_nom = 56 And Con56 <> 0 Then Con56L = Format(!ded_nom, "##,##0.00")
'                If !con_nom = 57 And Con57 <> 0 Then Con57L = Format(!ded_nom, "##,##0.00")
'                If !con_nom = 58 And Con58 <> 0 Then Con58L = Format(!ded_nom, "##,##0.00")
'             End If
'          Else
'             Totper = Con1 + Con2
'             Totded = Con51 + Con52 + Con53 + Con54 + Con55 + Con56 + Con57 + Con58
'             TotNeto = Totper - Totded
'             Campos = "" & Dep & ",'" & depto & "'," & Num & ",'" & NOM & "'"
'             de.cn.Execute "Insert into nomespecial ( dep_list,Depto_List,Num_list,Nom_list) Values (" & Campos & ")"
'       '---------- comienza otro empleado
'             Emp = !emp_nom
'             Dep = !departamento
'             If rsDepartamentos.RecordCount > 0 Then
'                rsDepartamentos.MoveFirst
'                rsDepartamentos.Find "cveDepartamento = " & Dep & ""
'                If rsDepartamentos.EOF Then
'                   depto = "no existe"
'                Else
'                   depto = rsDepartamentos!departamento
'                End If
'             End If
'             Num = !emp_nom
'             NOM = !empleado
'             Con1 = 0
'             Con2 = 0
'             Totper = 0
'             Con51 = 0
'             Con52 = 0
'             Con53 = 0
'             Con54 = 0
'             Con55 = 0
'             Con56 = 0
'             Con57 = 0
'             Con58 = 0
'             Totded = 0
'             TotNeto = 0
'             ' campos de texto para que no ponga ceros en reporte
'             Con1L = " "
'             Con2L = " "
'             Con51L = " "
'             Con52L = " "
'             Con53L = " "
'             Con54L = " "
'             Con55L = " "
'             Con56L = " "
'             Con57L = " "
'             Con58L = " "
'             '-----------
'             If !con_nom < 50 Then
'                If !con_nom = 1 Then Con1 = !per_nom
'                If !con_nom = 2 Then Con2 = !per_nom
'                If !con_nom = 1 And Con1 <> 0 Then Con1L = Format(!per_nom, "##,##0.00")
'                If !con_nom = 2 And Con2 <> 0 Then Con2L = Format(!per_nom, "##,##0.00")
'
'             Else
'                If !con_nom = 51 Then Con51 = !ded_nom
'                If !con_nom = 52 Then Con52 = !ded_nom
'                If !con_nom = 53 Then Con53 = !ded_nom
'                If !con_nom = 54 Then Con54 = !ded_nom
'                If !con_nom = 55 Then Con55 = !ded_nom
'                If !con_nom = 56 Then Con56 = !ded_nom
'                If !con_nom = 57 Then Con57 = !ded_nom
'                If !con_nom = 58 Then Con58 = !ded_nom
'                If !con_nom = 51 And Con51 <> 0 Then Con51L = Format(!ded_nom, "##,##0.00")
'                If !con_nom = 52 And Con52 <> 0 Then Con52L = Format(!ded_nom, "##,##0.00")
'                If !con_nom = 53 And Con53 <> 0 Then Con53L = Format(!ded_nom, "##,##0.00")
'                If !con_nom = 54 And Con54 <> 0 Then Con54L = Format(!ded_nom, "##,##0.00")
'                If !con_nom = 55 And Con55 <> 0 Then Con55L = Format(!ded_nom, "##,##0.00")
'                If !con_nom = 56 And Con56 <> 0 Then Con56L = Format(!ded_nom, "##,##0.00")
'                If !con_nom = 57 And Con57 <> 0 Then Con57L = Format(!ded_nom, "##,##0.00")
'                If !con_nom = 58 And Con58 <> 0 Then Con58L = Format(!ded_nom, "##,##0.00")
'             End If
'          End If
'          .MoveNext
'       Loop
'       Totper = Con1 + Con2 + Con3 + Con4
'       Totded = Con51 + Con52 + Con53 + Con54 + Con55 + Con56 + Con57 + Con58
'       TotNeto = Totper - Totded
'       Campos = "" & Dep & ",'" & depto & "'," & Num & ",'" & NOM & "'"
'             de.cn.Execute "Insert into nomespecial ( dep_list,Depto_List,Num_list,Nom_list) Values (" & Campos & ")"
'
'   End With
'End If
'
'End Sub
'
'
'
'Public Sub GrabaTotales()
'Dim Conc
'Dim con(1 To 13)
'Dim DES(1 To 13)
'Dim X
'X = 1
'Total(1) = 0
'Total(2) = 0
'Total(3) = 0
'Total(4) = 0
'Total(5) = 0
'Total(6) = 0
'Total(7) = 0
'Total(8) = 0
'Total(9) = 0
'Total(10) = 0
'Total(11) = 0
'Total(12) = 0
'Total(13) = 0
'
'If rsvwNomina.RecordCount > 0 Then
'   With rsvwNomina
'       .MoveFirst
'       Conc = !con_nom
'       con(X) = !con_nom
'       DES(X) = !Des_Con
'       Do While Not .EOF
'          If Conc = !con_nom Then
'             If Conc < 50 Then
'                Total(X) = Total(X) + !per_nom
'                Total(13) = Total(13) + !per_nom
'             Else
'                Total(X) = Total(X) + !ded_nom
'                Total(13) = Total(13) - !ded_nom
'             End If
'          Else
'             Conc = !con_nom
'             X = X + 1
'             con(X) = !con_nom
'             DES(X) = !Des_Con
'             If Conc < 50 Then
'                Total(X) = Total(X) + !per_nom
'                Total(13) = Total(13) + !per_nom
'             Else
'                Total(X) = Total(X) + !ded_nom
'                Total(13) = Total(13) - !ded_nom
'             End If
'          End If
'          .MoveNext
'       Loop
'   End With
'End If
''Total(8) = Total(1) + Total(2) + Total(3) + Total(4) + Total(5) + Total(6) + Total(7)
'drNominr01.Sections("reportfooter").Controls("lblcon1").Caption = con(1)
'drNominr01.Sections("reportfooter").Controls("lbldes1").Caption = DES(1)
'drNominr01.Sections("reportfooter").Controls("lbltot1").Caption = Format(Total(1), "##,###.00")
'drNominr01.Sections("reportfooter").Controls("lblcon2").Caption = con(2)
'drNominr01.Sections("reportfooter").Controls("lbldes2").Caption = DES(2)
'drNominr01.Sections("reportfooter").Controls("lbltot2").Caption = Format(Total(2), "##,###.00")
'drNominr01.Sections("reportfooter").Controls("lblcon3").Caption = con(3)
'drNominr01.Sections("reportfooter").Controls("lbldes3").Caption = DES(3)
'drNominr01.Sections("reportfooter").Controls("lbltot3").Caption = Format(Total(3), "##,###.00")
'drNominr01.Sections("reportfooter").Controls("lblcon4").Caption = con(4)
'drNominr01.Sections("reportfooter").Controls("lbldes4").Caption = DES(4)
'drNominr01.Sections("reportfooter").Controls("lbltot4").Caption = Format(Total(4), "##,###.00")
'drNominr01.Sections("reportfooter").Controls("lblcon5").Caption = con(5)
'drNominr01.Sections("reportfooter").Controls("lbldes5").Caption = DES(5)
'drNominr01.Sections("reportfooter").Controls("lbltot5").Caption = Format(Total(5), "##,###.00")
'drNominr01.Sections("reportfooter").Controls("lblcon6").Caption = con(6)
'drNominr01.Sections("reportfooter").Controls("lbldes6").Caption = DES(6)
'drNominr01.Sections("reportfooter").Controls("lbltot6").Caption = Format(Total(6), "##,###.00")
'drNominr01.Sections("reportfooter").Controls("lblcon7").Caption = con(7)
'drNominr01.Sections("reportfooter").Controls("lbldes7").Caption = DES(7)
'drNominr01.Sections("reportfooter").Controls("lbltot7").Caption = Format(Total(7), "##,###.00")
'drNominr01.Sections("reportfooter").Controls("lblcon8").Caption = con(8)
'drNominr01.Sections("reportfooter").Controls("lbldes8").Caption = DES(8)
'drNominr01.Sections("reportfooter").Controls("lbltot8").Caption = Format(Total(8), "##,###.00")
'drNominr01.Sections("reportfooter").Controls("lblcon9").Caption = con(9)
'drNominr01.Sections("reportfooter").Controls("lbldes9").Caption = DES(9)
'drNominr01.Sections("reportfooter").Controls("lbltot9").Caption = Format(Total(9), "##,###.00")
'drNominr01.Sections("reportfooter").Controls("lblcon10").Caption = con(10)
'drNominr01.Sections("reportfooter").Controls("lbldes10").Caption = DES(10)
'drNominr01.Sections("reportfooter").Controls("lbltot10").Caption = Format(Total(10), "##,###.00")
'drNominr01.Sections("reportfooter").Controls("lblcon11").Caption = con(11)
'drNominr01.Sections("reportfooter").Controls("lbldes11").Caption = DES(11)
'drNominr01.Sections("reportfooter").Controls("lbltot11").Caption = Format(Total(11), "##,###.00")
'drNominr01.Sections("reportfooter").Controls("lblcon12").Caption = con(12)
'drNominr01.Sections("reportfooter").Controls("lbldes12").Caption = DES(12)
'drNominr01.Sections("reportfooter").Controls("lbltot12").Caption = Format(Total(12), "##,###.00")
'drNominr01.Sections("reportfooter").Controls("lblcon13").Caption = ""
'drNominr01.Sections("reportfooter").Controls("lbldes13").Caption = "Total General"
'drNominr01.Sections("reportfooter").Controls("lbltot13").Caption = Format(Total(13), "##,###.00")
'
'End Sub
'
'Private Sub cmdSalir_Click()
'    Unload frmnominr07
'End Sub
'
'
'Private Sub Command1_Click()
'
'End Sub
'
''Private Sub Form_Load()
''    Set rsvwNomina2 = New ADODB.Recordset
''    Set rsNomEspecial = New ADODB.Recordset
''    Set rsDepartamentos = New ADODB.Recordset
''    rsvwNomina2.Open "select * from vwnomina2 order by emp_nom", de.cn, adOpenKeyset, adLockReadOnly
''    rsNomEspecial.Open "select * from vwnomina2 order by emp_nom", de.cn, adOpenKeyset, adLockPessimistic
''    rsDepartamentos.Open "select * from deptosnom order by cveDepartamento", de.cn, adOpenKeyset, adLockReadOnly
''    Check1.Value = 1
''    Check2.Value = 1
''    Check3.Value = 1
''    Check4.Value = 1
''    Check5.Value = 1
''    Check6.Value = 1
''    Check7.Value = 1
''    Check8.Value = 1
''    Check9.Value = 1
''    Check10.Value = 1
''    Check11.Value = 1
''    Check12.Value = 1
''    Check13.Value = 1
''    Check14.Value = 1
''    Check15.Value = 1
''    Check16.Value = 1
''    Check17.Value = 1
''    Check18.Value = 1
''    Check19.Value = 1
''    Check20.Value = 1
''
''End Sub
''
''
''Private Sub OptAlgunos_Click()
''    Check1.Value = 0
''    Check2.Value = 0
''    Check3.Value = 0
''    Check4.Value = 0
''    Check5.Value = 0
''    Check6.Value = 0
''    Check7.Value = 0
''    Check8.Value = 0
''    Check9.Value = 0
''    Check10.Value = 0
''    Check11.Value = 0
''    Check12.Value = 0
''    Check13.Value = 0
''    Check14.Value = 0
''    Check15.Value = 0
''    Check16.Value = 0
''    Check17.Value = 0
''    Check18.Value = 0
''    Check19.Value = 0
''    Check20.Value = 0
''
''End Sub
''
''Private Sub optTodos_Click()
''
''    Check1.Value = 1
''    Check2.Value = 1
''    Check3.Value = 1
''    Check4.Value = 1
''    Check5.Value = 1
''    Check6.Value = 1
''    Check7.Value = 1
''    Check8.Value = 1
''    Check9.Value = 1
''    Check10.Value = 1
''    Check11.Value = 1
''    Check12.Value = 1
''    Check13.Value = 1
''    Check14.Value = 1
''    Check15.Value = 1
''    Check16.Value = 1
''    Check17.Value = 1
''    Check18.Value = 1
''    Check19.Value = 1
''    Check20.Value = 1
''
''End Sub
''
''Private Sub txtsem_KeyPress(KeyAscii As Integer)
''Dim intNumero As Integer
''    Select Case KeyAscii
''        Case 8
''            Exit Sub
''        Case 13
''        cmdimprime.SetFocus
''        Case 27
''            Unload Me
''        Case Is < Asc("0"), Is > Asc("9")
''            MsgBox "El valor debe ser numerico", vbCritical, "nomina"
''            KeyAscii = 0
''
''    End Select
''End Sub
Private Sub Command1_Click()
arListaAsistencia.DataControl1.ConnectionString = de.cn.ConnectionString
Dim varin
varin = ""
If optTodos Then
    arListaAsistencia.DataControl1.Source = "select * from vwListaAsistencia order by Departamento,Emp_nom"
Else
    Dim r
    varin = ""
    For r = 1 To sprDep.MaxRows
        
        sprDep.Row = r
        sprDep.Col = 3
        If sprDep.Value = 1 Then
            sprDep.Col = 1
            varin = varin + sprDep.Text + ","
        End If
    Next r
    If varin = "" Then
        MsgBox "Seleccione un departamento", vbCritical, "Error"
        Exit Sub
    Else
        varin = varin + "0"
    End If
    
    arListaAsistencia.DataControl1.Source = "select * from vwListaAsistencia where departamento in ( " & varin & ") order by Departamento,Emp_nom"
    arListaAsistencia.GroupFooter1.NewPage = ddNPAfter
End If
arListaAsistencia.lblSemana.Caption = txtSem

arListaAsistencia.Show
End Sub

Private Sub Form_Load()
Dim rs As ADODB.Recordset
Set rs = New ADODB.Recordset
rs.Open "select * from deptosnom order by cvedepartamento", de.cn, adOpenKeyset, adLockPessimistic

sprDep.MaxRows = 0
sprDep.MaxRows = rs.RecordCount
Dim x
For x = 1 To rs.RecordCount
    sprDep.Row = x
    sprDep.Col = 1
    sprDep.Text = rs!cvedepartamento
    sprDep.Col = 2
    sprDep.Text = rs!departamento
    rs.MoveNext
Next x
End Sub

Private Sub OptAlgunos_Click()
sprDep.Visible = True

End Sub

Private Sub optTodos_Click()
sprDep.Visible = False

End Sub
