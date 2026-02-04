VERSION 5.00
Begin VB.Form FrmNominr05 
   BackColor       =   &H8000000D&
   Caption         =   "Listado de Nomina (Resumido)"
   ClientHeight    =   4800
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   7140
   LinkTopic       =   "Form1"
   ScaleHeight     =   4800
   ScaleWidth      =   7140
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      Caption         =   "Tipo Nomina"
      Height          =   2715
      Left            =   675
      TabIndex        =   6
      Top             =   1050
      Width           =   6090
      Begin VB.TextBox txtTitulo 
         Enabled         =   0   'False
         Height          =   840
         Left            =   450
         MultiLine       =   -1  'True
         TabIndex        =   9
         Top             =   1575
         Width           =   5415
      End
      Begin VB.OptionButton OptEspecial 
         Caption         =   "Especial"
         Height          =   390
         Left            =   300
         TabIndex        =   8
         Top             =   900
         Width           =   5040
      End
      Begin VB.OptionButton OptNormal 
         Caption         =   "Normal"
         Height          =   390
         Left            =   300
         TabIndex        =   7
         Top             =   300
         Value           =   -1  'True
         Width           =   4590
      End
      Begin VB.Label Label3 
         Caption         =   "Titulo de Nomina:"
         Height          =   240
         Left            =   525
         TabIndex        =   10
         Top             =   1350
         Width           =   1440
      End
   End
   Begin VB.CommandButton Command1 
      BackColor       =   &H00C0FFFF&
      Caption         =   "Imprimir"
      Height          =   615
      Left            =   2250
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   4050
      Width           =   1065
   End
   Begin VB.CommandButton cmdimprime 
      BackColor       =   &H00C0FFFF&
      Caption         =   "&Imprimir"
      CausesValidation=   0   'False
      Height          =   615
      Left            =   2250
      Style           =   1  'Graphical
      TabIndex        =   2
      ToolTipText     =   "Imprimir"
      Top             =   4050
      Visible         =   0   'False
      Width           =   1095
   End
   Begin VB.CommandButton cmdSalir 
      BackColor       =   &H00C0FFFF&
      Caption         =   "&Salir"
      CausesValidation=   0   'False
      Height          =   615
      Left            =   4125
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   4050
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
      Left            =   2160
      MaxLength       =   2
      TabIndex        =   0
      Top             =   480
      Width           =   615
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      BackColor       =   &H0080FFFF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "LISTADO DE NOMINA"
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
      Left            =   840
      TabIndex        =   4
      Top             =   120
      Width           =   5640
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "Semana No."
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   960
      TabIndex        =   3
      Top             =   525
      Width           =   990
   End
End
Attribute VB_Name = "FrmNominr05"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Clave, punto As String
Dim alta As Boolean
Dim book
Dim Pun As Integer
Dim Total(1 To 15) As Double
Dim rsvwNomina2 As ADODB.Recordset
Dim rsNomEspecial As ADODB.Recordset
Dim rsDepartamentos As ADODB.Recordset
Dim rsCuantos As ADODB.Recordset
Dim Totalempl As Double

Private Sub cmdimprime_click()
   ' On Error GoTo Error
'    De.rscmNomina_Grouping.Requery
    GrabaRegistros
    rsNomEspecial.Requery
    
    'De.rscmNomResum_Grouping.Requery
    If de.rscmNomResum_Grouping.State = 1 Then de.rscmNomResum_Grouping.Close
    de.rscmNomResum_Grouping.Open
    
    rsCuantos.Requery
    Totalempl = rsCuantos.RecordCount
    drNominr05.Sections("reportfooter").Controls("lbltotempl").Caption = Totalempl
    drNominr05.Sections("PAGEHEADER").Controls("lblSEM").Caption = FrmNominr05.txtSem.Text
'    De.rscmNomina_Grouping.Requery
    drNominr05.Orientation = rptOrientLandscape
  
    
    drNominr05.Show
    
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Public Sub GrabaRegistros()
    Dim Emp, Conc
    Dim Dep, depto, Num, Nom, Con1, Con2, Con3, Con4, Con5, Totper, Con51, Con52, Con53, Con54, Con55, Con56, Con57, Con58, Con59, Con60, Con61, Con62, Totded, TotNeto, Con1L, Con2L, Con3L, Con4L, Con5L, Con51L, Con52L, Con53L, Con54L, Con55L, Con56L, Con57L, Con58L, Con59L, Con60L, Con61L, Con62L, Con90L, Con91L
    de.cn.Execute "delete nomespecial"
    If rsvwNomina2.RecordCount > 0 Then
       With rsvwNomina2
           .MoveFirst
           Con1 = 0
           Con2 = 0
           Con3 = 0
           Con4 = 0
           Con5 = 0
           Totper = 0
           Con51 = 0
           Con52 = 0
           Con53 = 0
           Con54 = 0
           Con55 = 0
           Con56 = 0
           Con57 = 0
           Con58 = 0
           Con59 = 0
           Con60 = 0
           Con61 = 0
           Con62 = 0
           Con90 = 0
           Con91 = 0
           Totded = 0
           TotNeto = 0
           ' campos de texto para que no ponga ceros en reporte
           Con1L = " "
           Con2L = " "
           Con3L = " "
           Con4L = " "
           Con5L = " "
           
           Con51L = " "
           Con52L = " "
           Con53L = " "
           Con54L = " "
           Con55L = " "
           Con56L = " "
           Con57L = " "
           Con58L = " "
           Con59L = " "
           Con60L = " "
           Con61L = " "
           Con62L = " "
           Con90L = " "
           Con91L = " "
           '-----------
           Emp = !emp_nom
           Dep = !dep_emp
           If rsDepartamentos.RecordCount > 0 Then
              rsDepartamentos.MoveFirst
              rsDepartamentos.Find "num_dep = " & Dep & ""
              If rsDepartamentos.EOF Then
                 depto = "no existe"
              Else
                 depto = rsDepartamentos!des_dep
              End If
           End If
           Num = !emp_nom
           Nom = !nom_emp
           Do While Not .EOF
              If Emp = !emp_nom Then
                 If !con_nom < 50 Then
                    If !con_nom = 1 Then Con1 = !per_nom
                    If !con_nom = 2 Then Con2 = !per_nom
                    If !con_nom = 3 Then Con3 = !per_nom
                    If !con_nom = 4 Then Con4 = !per_nom
                    If !con_nom = 5 Then Con5 = !per_nom
                    If !con_nom = 1 And Con1 <> 0 Then Con1L = Format(!per_nom, "##,##0.00")
                    If !con_nom = 2 And Con2 <> 0 Then Con2L = Format(!per_nom, "##,##0.00")
                    If !con_nom = 3 And Con3 <> 0 Then Con3L = Format(!per_nom, "##,##0.00")
                    If !con_nom = 4 And Con4 <> 0 Then Con4L = Format(!per_nom, "##,##0.00")
                    If !con_nom = 5 And Con5 <> 0 Then Con5L = Format(!per_nom, "##,##0.00")
                 Else
                    If !con_nom = 51 Then Con51 = !ded_nom
                    If !con_nom = 52 Then Con52 = !ded_nom
                    If !con_nom = 53 Then Con53 = !ded_nom
                    If !con_nom = 54 Then Con54 = !ded_nom
                    If !con_nom = 55 Then Con55 = !ded_nom
                    If !con_nom = 56 Then Con56 = !ded_nom
                    If !con_nom = 57 Then Con57 = !ded_nom
                    If !con_nom = 58 Then Con58 = !ded_nom
                    If !con_nom = 59 Then Con59 = !ded_nom
                    If !con_nom = 60 Then Con60 = !ded_nom
                    If !con_nom = 61 Then Con61 = !ded_nom
                    If !con_nom = 62 Then Con62 = !ded_nom
                    If !con_nom = 90 Then Con90 = !ded_nom
                    If !con_nom = 91 Then Con91 = !ded_nom
                    If !con_nom = 51 And Con51 <> 0 Then Con51L = Format(!ded_nom, "##,##0.00")
                    If !con_nom = 52 And Con52 <> 0 Then Con52L = Format(!ded_nom, "##,##0.00")
                    If !con_nom = 53 And Con53 <> 0 Then Con53L = Format(!ded_nom, "##,##0.00")
                    If !con_nom = 54 And Con54 <> 0 Then Con54L = Format(!ded_nom, "##,##0.00")
                    If !con_nom = 55 And Con55 <> 0 Then Con55L = Format(!ded_nom, "##,##0.00")
                    If !con_nom = 56 And Con56 <> 0 Then Con56L = Format(!ded_nom, "##,##0.00")
                    If !con_nom = 57 And Con57 <> 0 Then Con57L = Format(!ded_nom, "##,##0.00")
                    If !con_nom = 58 And Con58 <> 0 Then Con58L = Format(!ded_nom, "##,##0.00")
                    If !con_nom = 59 And Con59 <> 0 Then Con59L = Format(!ded_nom, "##,##0.00")
                    If !con_nom = 60 And Con60 <> 0 Then Con60L = Format(!ded_nom, "##,##0.00")
                    If !con_nom = 61 And Con61 <> 0 Then Con61L = Format(!ded_nom, "##,##0.00")
                    If !con_nom = 62 And Con62 <> 0 Then Con62L = Format(!ded_nom, "##,##0.00")
                    If !con_nom = 90 And Con90 <> 0 Then Con90L = Format(!ded_nom, "##,##0.00")
                    If !con_nom = 91 And Con91 <> 0 Then Con91L = Format(!ded_nom, "##,##0.00")
                 End If
              Else
                 Totper = Con1 + Con2 + Con3 + Con4 + Con5
                 Totded = Con51 + Con52 + Con53 + Con54 + Con55 + Con56 + Con57 + Con58 + Con59 + Con60 + Con61 + Con62
                 TotNeto = Totper - Totded
                 Campos = "" & Dep & ",'" & depto & "'," & Num & ",'" & Nom & "'," & Con1 & "," & Con2 & "," & Con3 & "," & Con4 & "," & Con5 & "," & Totper & "," & Con51 & "," & Con52 & "," & Con53 & "," & Con54 & "," & Con55 & "," & Con56 & "," & Con57 & "," & Con58 & "," & Con59 & ", " & Con60 & ", " & Con61 & ", " & Con62 & ", " & Con90 & "," & Con91 & "," & Totded & "," & TotNeto & ",'" & Con1L & "','" & Con2L & "','" & Con3L & "','" & Con4L & "','" & Con5L & "','" & Con51L & "','" & Con52L & "','" & Con53L & "','" & Con54L & "','" & Con55L & "','" & Con56L & "','" & Con57L & "','" & Con58L & "','" & Con59L & "', '" & Con60L & "', '" & Con61L & "','" & Con62L & "','" & Con90L & "','" & Con91L & "'"
                 de.cn.Execute "Insert into nomespecial Values (" & Campos & ")"
           '---------- comienza otro empleado
                 Emp = !emp_nom
                 Dep = !dep_emp
                 If rsDepartamentos.RecordCount > 0 Then
                    rsDepartamentos.MoveFirst
                    rsDepartamentos.Find "num_dep = " & Dep & ""
                    If rsDepartamentos.EOF Then
                       depto = "no existe"
                    Else
                       depto = rsDepartamentos!des_dep
                    End If
                 End If
                 Num = !emp_nom
                 Nom = !nom_emp
                 Con1 = 0
                 Con2 = 0
                 Con3 = 0
                 Con4 = 0
                 Con5 = 0
                 
                 Totper = 0
                 Con51 = 0
                 Con52 = 0
                 Con53 = 0
                 Con54 = 0
                 Con55 = 0
                 Con56 = 0
                 Con57 = 0
                 Con58 = 0
                 Con59 = 0
                 Con60 = 0
                 Con61 = 0
                 Con62 = 0
                 Con90 = 0
                 Con91 = 0
                 Totded = 0
                 TotNeto = 0
                 ' campos de texto para que no ponga ceros en reporte
                 Con1L = " "
                 Con2L = " "
                 Con3L = " "
                 Con4L = " "
                 Con5L = " "
                 Con51L = " "
                 Con52L = " "
                 Con53L = " "
                 Con54L = " "
                 Con55L = " "
                 Con56L = " "
                 Con57L = " "
                 Con58L = " "
                 Con59L = " "
                 Con60L = " "
                 Con61L = " "
                 Con62L = " "
                 Con90L = " "
                 Con91L = " "
                 '-----------
                 If !con_nom < 50 Then
                    If !con_nom = 1 Then Con1 = !per_nom
                    If !con_nom = 2 Then Con2 = !per_nom
                    If !con_nom = 3 Then Con3 = !per_nom
                    If !con_nom = 4 Then Con4 = !per_nom
                    If !con_nom = 5 Then Con5 = !per_nom
                    If !con_nom = 1 And Con1 <> 0 Then Con1L = Format(!per_nom, "##,##0.00")
                    If !con_nom = 2 And Con2 <> 0 Then Con2L = Format(!per_nom, "##,##0.00")
                    If !con_nom = 3 And Con3 <> 0 Then Con3L = Format(!per_nom, "##,##0.00")
                    If !con_nom = 4 And Con4 <> 0 Then Con4L = Format(!per_nom, "##,##0.00")
                    If !con_nom = 5 And Con5 <> 0 Then Con5L = Format(!per_nom, "##,##0.00")
                 
                 Else
                    If !con_nom = 51 Then Con51 = !ded_nom
                    If !con_nom = 52 Then Con52 = !ded_nom
                    If !con_nom = 53 Then Con53 = !ded_nom
                    If !con_nom = 54 Then Con54 = !ded_nom
                    If !con_nom = 55 Then Con55 = !ded_nom
                    If !con_nom = 56 Then Con56 = !ded_nom
                    If !con_nom = 57 Then Con57 = !ded_nom
                    If !con_nom = 58 Then Con58 = !ded_nom
                    If !con_nom = 59 Then Con59 = !ded_nom
                    If !con_nom = 60 Then Con58 = !ded_nom
                    If !con_nom = 61 Then Con59 = !ded_nom
                    If !con_nom = 62 Then Con90 = !ded_nom
                    If !con_nom = 90 Then Con90 = !ded_nom
                    If !con_nom = 91 Then Con91 = !ded_nom
                    If !con_nom = 51 And Con51 <> 0 Then Con51L = Format(!ded_nom, "##,##0.00")
                    If !con_nom = 52 And Con52 <> 0 Then Con52L = Format(!ded_nom, "##,##0.00")
                    If !con_nom = 53 And Con53 <> 0 Then Con53L = Format(!ded_nom, "##,##0.00")
                    If !con_nom = 54 And Con54 <> 0 Then Con54L = Format(!ded_nom, "##,##0.00")
                    If !con_nom = 55 And Con55 <> 0 Then Con55L = Format(!ded_nom, "##,##0.00")
                    If !con_nom = 56 And Con56 <> 0 Then Con56L = Format(!ded_nom, "##,##0.00")
                    If !con_nom = 57 And Con57 <> 0 Then Con57L = Format(!ded_nom, "##,##0.00")
                    If !con_nom = 58 And Con58 <> 0 Then Con58L = Format(!ded_nom, "##,##0.00")
                    If !con_nom = 59 And Con59 <> 0 Then Con59L = Format(!ded_nom, "##,##0.00")
                    If !con_nom = 60 And Con60 <> 0 Then Con60L = Format(!ded_nom, "##,##0.00")
                    If !con_nom = 61 And Con61 <> 0 Then Con61L = Format(!ded_nom, "##,##0.00")
                    If !con_nom = 62 And Con62 <> 0 Then Con62L = Format(!ded_nom, "##,##0.00")
                    If !con_nom = 90 And Con90 <> 0 Then Con90L = Format(!ded_nom, "##,##0.00")
                    If !con_nom = 91 And Con91 <> 0 Then Con91L = Format(!ded_nom, "##,##0.00")
                 End If
              End If
              .MoveNext
           Loop
           Totper = Con1 + Con2 + Con3 + Con4 + Con5
           Totded = Con51 + Con52 + Con53 + Con54 + Con55 + Con56 + Con57 + Con58 + Con59 + Con60 + Con61 + Con62
           TotNeto = Totper - Totded
           Campos = "" & Dep & ",'" & depto & "'," & Num & ",'" & Nom & "'," & Con1 & "," & Con2 & "," & Con3 & "," & Con4 & "," & Con5 & "," & Totper & "," & Con51 & "," & Con52 & "," & Con53 & "," & Con54 & "," & Con55 & "," & Con56 & "," & Con57 & "," & Con58 & "," & Con59 & ", " & Con60 & ", " & Con61 & ", " & Con62 & "," & Con90 & "," & Con91 & "," & Totded & "," & TotNeto & ",'" & Con1L & "','" & Con2L & "','" & Con3L & "','" & Con4L & "','" & Con5L & "','" & Con51L & "','" & Con52L & "','" & Con53L & "','" & Con54L & "','" & Con55L & "','" & Con56L & "','" & Con57L & "','" & Con58L & "','" & Con59L & "', '" & Con60L & "','" & Con61L & "','" & Con62L & "','" & Con90L & "','" & Con91L & "'"
           de.cn.Execute "Insert into nomespecial Values (" & Campos & ")"
       End With
    End If
End Sub



Public Sub GrabaTotales()
    Dim Conc
    Dim Con(1 To 15)
    Dim Des(1 To 15)
    Dim x
    x = 1
    Total(1) = 0
    Total(2) = 0
    Total(3) = 0
    Total(4) = 0
    Total(5) = 0
    Total(6) = 0
    Total(7) = 0
    Total(8) = 0
    Total(9) = 0
    Total(10) = 0
    Total(11) = 0
    Total(12) = 0
    Total(13) = 0
    Total(14) = 0
    Total(15) = 0
    
    If rsvwNomina.RecordCount > 0 Then
       With rsvwNomina
           .MoveFirst
           Conc = !con_nom
           Con(x) = !con_nom
           Des(x) = !Des_Con
           Do While Not .EOF
              If Conc = !con_nom Then
                 If Conc < 50 Then
                    Total(x) = Total(x) + !per_nom
                    Total(15) = Total(14) + !per_nom
                 Else
                    Total(x) = Total(x) + !ded_nom
                    Total(15) = Total(14) - !ded_nom
                 End If
              Else
                 Conc = !con_nom
                 x = x + 1
                 Con(x) = !con_nom
                 Des(x) = !Des_Con
                 If Conc < 50 Then
                    Total(x) = Total(x) + !per_nom
                    Total(15) = Total(15) + !per_nom
                 Else
                    Total(x) = Total(x) + !ded_nom
                    Total(15) = Total(15) - !ded_nom
                 End If
              End If
              .MoveNext
           Loop
       End With
    End If
    'Total(8) = Total(1) + Total(2) + Total(3) + Total(4) + Total(5) + Total(6) + Total(7)
    drNominr01.Sections("reportfooter").Controls("lblcon1").Caption = Con(1)
    drNominr01.Sections("reportfooter").Controls("lbldes1").Caption = Des(1)
    drNominr01.Sections("reportfooter").Controls("lbltot1").Caption = Format(Total(1), "##,###.00")
    drNominr01.Sections("reportfooter").Controls("lblcon2").Caption = Con(2)
    drNominr01.Sections("reportfooter").Controls("lbldes2").Caption = Des(2)
    drNominr01.Sections("reportfooter").Controls("lbltot2").Caption = Format(Total(2), "##,###.00")
    drNominr01.Sections("reportfooter").Controls("lblcon3").Caption = Con(3)
    drNominr01.Sections("reportfooter").Controls("lbldes3").Caption = Des(3)
    drNominr01.Sections("reportfooter").Controls("lbltot3").Caption = Format(Total(3), "##,###.00")
    drNominr01.Sections("reportfooter").Controls("lblcon4").Caption = Con(4)
    drNominr01.Sections("reportfooter").Controls("lbldes4").Caption = Des(4)
    drNominr01.Sections("reportfooter").Controls("lbltot4").Caption = Format(Total(4), "##,###.00")
    drNominr01.Sections("reportfooter").Controls("lblcon5").Caption = Con(5)
    drNominr01.Sections("reportfooter").Controls("lbldes5").Caption = Des(5)
    drNominr01.Sections("reportfooter").Controls("lbltot5").Caption = Format(Total(5), "##,###.00")
    drNominr01.Sections("reportfooter").Controls("lblcon6").Caption = Con(6)
    drNominr01.Sections("reportfooter").Controls("lbldes6").Caption = Des(6)
    drNominr01.Sections("reportfooter").Controls("lbltot6").Caption = Format(Total(6), "##,###.00")
    drNominr01.Sections("reportfooter").Controls("lblcon7").Caption = Con(7)
    drNominr01.Sections("reportfooter").Controls("lbldes7").Caption = Des(7)
    drNominr01.Sections("reportfooter").Controls("lbltot7").Caption = Format(Total(7), "##,###.00")
    drNominr01.Sections("reportfooter").Controls("lblcon8").Caption = Con(8)
    drNominr01.Sections("reportfooter").Controls("lbldes8").Caption = Des(8)
    drNominr01.Sections("reportfooter").Controls("lbltot8").Caption = Format(Total(8), "##,###.00")
    drNominr01.Sections("reportfooter").Controls("lblcon9").Caption = Con(9)
    drNominr01.Sections("reportfooter").Controls("lbldes9").Caption = Des(9)
    drNominr01.Sections("reportfooter").Controls("lbltot9").Caption = Format(Total(9), "##,###.00")
    drNominr01.Sections("reportfooter").Controls("lblcon10").Caption = Con(10)
    drNominr01.Sections("reportfooter").Controls("lbldes10").Caption = Des(10)
    drNominr01.Sections("reportfooter").Controls("lbltot10").Caption = Format(Total(10), "##,###.00")
    drNominr01.Sections("reportfooter").Controls("lblcon11").Caption = Con(11)
    drNominr01.Sections("reportfooter").Controls("lbldes11").Caption = Des(11)
    drNominr01.Sections("reportfooter").Controls("lbltot11").Caption = Format(Total(11), "##,###.00")
    drNominr01.Sections("reportfooter").Controls("lblcon12").Caption = Con(12)
    drNominr01.Sections("reportfooter").Controls("lbldes12").Caption = Des(12)
    drNominr01.Sections("reportfooter").Controls("lbltot12").Caption = Format(Total(12), "##,###.00")
    
    drNominr01.Sections("reportfooter").Controls("lblcon13").Caption = Con(13)
    drNominr01.Sections("reportfooter").Controls("lbldes13").Caption = Des(13)
    drNominr01.Sections("reportfooter").Controls("lbltot13").Caption = Format(Total(13), "##,###.00")
    drNominr01.Sections("reportfooter").Controls("lblcon14").Caption = Con(14)
    drNominr01.Sections("reportfooter").Controls("lbldes14").Caption = Des(14)
    drNominr01.Sections("reportfooter").Controls("lbltot14").Caption = Format(Total(14), "##,###.00")
    
    drNominr01.Sections("reportfooter").Controls("lblcon13").Caption = ""
    drNominr01.Sections("reportfooter").Controls("lbldes13").Caption = "Total General"
    drNominr01.Sections("reportfooter").Controls("lbltot13").Caption = Format(Total(13), "##,###.00")
End Sub

Private Sub cmdSalir_Click()
    Unload FrmNominr05
End Sub

Private Sub Command1_Click()
    Dim RSCONFIG As ADODB.Recordset
    Set RSCONFIG = New ADODB.Recordset
    RSCONFIG.Open "select * from configuraciones", de.cn, adOpenKeyset, adLockReadOnly
    If RSCONFIG.RecordCount = 0 Then
        MsgBox "NO TIENE CONFIGURACIONES DEL SISTEMA ASIGANDAS. REVISE!!!", vbInformation, "REVISE"
        Exit Sub
    End If
    

    varHistorico = 0
    varSemanal = 1
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    Dim rsCon As ADODB.Recordset
    Set rsCon = New ADODB.Recordset
    Dim arrCon(1 To 16) As String
    If OptNormal Then
        rs.Open "Select * from conceptos where Habilitado = 1", de.cn, adOpenStatic, adLockReadOnly
    Else
        rs.Open "Select * from TMPconcepto ", de.cn, adOpenStatic, adLockReadOnly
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
    If OptNormal Then
        rsCon.Open "Select * from conceptos where habilitado = 1 order by orden", de.cn, adOpenStatic, adLockReadOnly
        arTotalesNomina.DataControl1.ConnectionString = de.cn.ConnectionString
        arTotalesNominaGeneral.DataControl1.ConnectionString = de.cn.ConnectionString
        arTotalesNomina.lblSemana.Caption = txtSem

        arTotalesNomina.Show
    Else
        
        
        rsCon.Open "Select CONCEPTO AS NUM_CON, CONCEPTOs.orden AS ORDEN from TMPconcepto inner join conceptos on tmpconcepto.concepto=conceptos.num_con  order by CONCEPTOs.orden ", de.cn, adOpenStatic, adLockReadOnly
        
    End If
    Dim i As Integer
    rsCon.MoveFirst
    i = 1
    If rsCon.RecordCount > 15 Then
        Do While i < 16
            arrCon(i) = rsCon!orden
            rsCon.MoveNext
            i = i + 1
        Loop
        arrCon(16) = rsCon!orden
    Else
        Do While i < rsCon.RecordCount + 1
            arrCon(i) = rsCon!orden
            rsCon.MoveNext
            i = i + 1
        Loop
        arrCon(16) = 9999
    End If
    Do While i < 16
            If Trim(arrCon(i)) = "" Then arrCon(i) = 0
            i = i + 1
    Loop
    arListadoNom.adoDatos.ConnectionString = de.cn.ConnectionString
    If OptNormal Then
                arListadoNom.adoDatos.Source = "Select d.cveDepartamento, e.cveEmpleado, e.Empleado, d.departamento, " & _
                "isnull((Select  case c.Efecto when 'P'  then n.Per_Nom when 'D' then n.Ded_Nom end as cantidad  from nomina n inner join CONCEPTOS c on n.Con_Nom = c.Num_Con where orden = " & arrCon(1) & " and n.Emp_Nom = e.cveEmpleado),  '') as c1, " & _
                "isnull((Select case c.Efecto when 'P'  then n.Per_Nom when 'D' then n.Ded_Nom end as cantidad from nomina n inner join CONCEPTOS c on n.Con_Nom = c.Num_Con where orden = " & arrCon(2) & " and n.Emp_Nom = e.cveEmpleado),  '') as c2, " & _
                "isnull((Select case c.Efecto when 'P'  then n.Per_Nom when 'D' then n.Ded_Nom end as cantidad from nomina n inner join CONCEPTOS c on n.Con_Nom = c.Num_Con where orden = " & arrCon(3) & " and n.Emp_Nom = e.cveEmpleado),  '') as c3, " & _
                "isnull((Select case c.Efecto when 'P'  then n.Per_Nom when 'D' then n.Ded_Nom end as cantidad from nomina n inner join CONCEPTOS c on n.Con_Nom = c.Num_Con where orden = " & arrCon(4) & " and n.Emp_Nom = e.cveEmpleado),  '') as c4, " & _
                "isnull((Select case c.Efecto when 'P'  then n.Per_Nom when 'D' then n.Ded_Nom end as cantidad from nomina n inner join CONCEPTOS c on n.Con_Nom = c.Num_Con where orden = " & arrCon(5) & " and n.Emp_Nom = e.cveEmpleado),  '') as c5, " & _
                "isnull((Select case c.Efecto when 'P'  then n.Per_Nom when 'D' then n.Ded_Nom end as cantidad from nomina n inner join CONCEPTOS c on n.Con_Nom = c.Num_Con where orden = " & arrCon(6) & " and n.Emp_Nom = e.cveEmpleado),  '') as c6, " & _
                "isnull((Select case c.Efecto when 'P'  then n.Per_Nom when 'D' then n.Ded_Nom end as cantidad from nomina n inner join CONCEPTOS c on n.Con_Nom = c.Num_Con where orden = " & arrCon(7) & " and n.Emp_Nom = e.cveEmpleado),  '') as c7, " & _
                "isnull((Select case c.Efecto when 'P'  then n.Per_Nom when 'D' then n.Ded_Nom end as cantidad from nomina n inner join CONCEPTOS c on n.Con_Nom = c.Num_Con where orden = " & arrCon(8) & " and n.Emp_Nom = e.cveEmpleado),  '') as c8, " & _
                "isnull((Select case c.Efecto when 'P'  then n.Per_Nom when 'D' then n.Ded_Nom end as cantidad from nomina n inner join CONCEPTOS c on n.Con_Nom = c.Num_Con where orden = " & arrCon(9) & " and n.Emp_Nom = e.cveEmpleado),  '') as c9, " & _
                "isnull((Select case c.Efecto when 'P'  then n.Per_Nom when 'D' then n.Ded_Nom end as cantidad from nomina n inner join CONCEPTOS c on n.Con_Nom = c.Num_Con where orden = " & arrCon(10) & " and n.Emp_Nom = e.cveEmpleado),  '') as c10, " & _
                "isnull((Select case c.Efecto when 'P'  then n.Per_Nom when 'D' then n.Ded_Nom end as cantidad from nomina n inner join CONCEPTOS c on n.Con_Nom = c.Num_Con where orden = " & arrCon(11) & " and n.Emp_Nom = e.cveEmpleado),  '') as c11, " & _
                "isnull((Select case c.Efecto when 'P'  then n.Per_Nom when 'D' then n.Ded_Nom end as cantidad from nomina n inner join CONCEPTOS c on n.Con_Nom = c.Num_Con where orden = " & arrCon(12) & " and n.Emp_Nom = e.cveEmpleado),  '') as c12, " & _
                "isnull((Select case c.Efecto when 'P'  then n.Per_Nom when 'D' then n.Ded_Nom end as cantidad from nomina n inner join CONCEPTOS c on n.Con_Nom = c.Num_Con where orden = " & arrCon(13) & " and n.Emp_Nom = e.cveEmpleado),  '') as c13, " & _
                "isnull((Select case c.Efecto when 'P'  then n.Per_Nom when 'D' then n.Ded_Nom end as cantidad from nomina n inner join CONCEPTOS c on n.Con_Nom = c.Num_Con where orden = " & arrCon(14) & " and n.Emp_Nom = e.cveEmpleado),  '') as c14, " & _
                "isnull((Select case c.Efecto when 'P'  then n.Per_Nom when 'D' then n.Ded_Nom end as cantidad from nomina n inner join CONCEPTOS c on n.Con_Nom = c.Num_Con where orden = " & arrCon(15) & " and n.Emp_Nom = e.cveEmpleado),  '') as c15,  " & _
                "ISNULL((Select SUM(Per_Nom) as percepciones from nomina n inner join conceptos c on n.con_nom = c.num_con where n.Emp_Nom = e.cveEmpleado and c.Orden > 15 and c.Num_Con < 50), ' ') percepciones, " & _
                "ISNULL((Select SUM(ded_Nom) as deducciones from nomina n inner join conceptos c on n.con_nom = c.num_con where n.Emp_Nom = e.cveEmpleado and c.Orden > 15 and c.Num_Con > 50), ' ') deducciones, " & _
                "(isnull((Select SUM(isnull(per_nom, 0)) from nomina where Emp_Nom = e.cveEmpleado and Con_Nom < 50), 0) - isnull((Select SUM(isnull(ded_nom, 0)) from nomina where Emp_Nom = e.cveEmpleado and Con_Nom >= 50), 0)) totalEmp " & _
                "from EMPLEADOS e " & _
                "inner join deptosnom d on e.departamento = d.cveDepartamento " & _
                "where e.cveEmpleado in (Select Emp_Nom from nomina) " & _
                "order by  d.cveDepartamento, e.cveEmpleado"
    Else
                varSemanal = 2 'para inidicarle que es semanal especial
                arListadoNom.Label1 = "Listado de Nomina Especial Semanal"
            
                arListadoNom.adoDatos.Source = "Select d.cveDepartamento, e.cveEmpleado, e.Empleado, d.departamento, " & _
                "isnull((Select  case c.Efecto when 'P'  then n.Per_Nom when 'D' then n.Ded_Nom end as cantidad  from nominaespecial n inner join CONCEPTOS c on n.Con_Nom = c.Num_Con where orden = " & arrCon(1) & " and n.Emp_Nom = e.cveEmpleado),  '') as c1, " & _
                "isnull((Select case c.Efecto when 'P'  then n.Per_Nom when 'D' then n.Ded_Nom end as cantidad from nominaespecial n inner join CONCEPTOS c on n.Con_Nom = c.Num_Con where orden = " & arrCon(2) & " and n.Emp_Nom = e.cveEmpleado),  '') as c2, " & _
                "isnull((Select case c.Efecto when 'P'  then n.Per_Nom when 'D' then n.Ded_Nom end as cantidad from nominaespecial n inner join CONCEPTOS c on n.Con_Nom = c.Num_Con where orden = " & arrCon(3) & " and n.Emp_Nom = e.cveEmpleado),  '') as c3, " & _
                "isnull((Select case c.Efecto when 'P'  then n.Per_Nom when 'D' then n.Ded_Nom end as cantidad from nominaespecial n inner join CONCEPTOS c on n.Con_Nom = c.Num_Con where orden = " & arrCon(4) & " and n.Emp_Nom = e.cveEmpleado),  '') as c4, " & _
                "isnull((Select case c.Efecto when 'P'  then n.Per_Nom when 'D' then n.Ded_Nom end as cantidad from nominaespecial n inner join CONCEPTOS c on n.Con_Nom = c.Num_Con where orden = " & arrCon(5) & " and n.Emp_Nom = e.cveEmpleado),  '') as c5, " & _
                "isnull((Select case c.Efecto when 'P'  then n.Per_Nom when 'D' then n.Ded_Nom end as cantidad from nominaespecial n inner join CONCEPTOS c on n.Con_Nom = c.Num_Con where orden = " & arrCon(6) & " and n.Emp_Nom = e.cveEmpleado),  '') as c6, " & _
                "isnull((Select case c.Efecto when 'P'  then n.Per_Nom when 'D' then n.Ded_Nom end as cantidad from nominaespecial n inner join CONCEPTOS c on n.Con_Nom = c.Num_Con where orden = " & arrCon(7) & " and n.Emp_Nom = e.cveEmpleado),  '') as c7, " & _
                "isnull((Select case c.Efecto when 'P'  then n.Per_Nom when 'D' then n.Ded_Nom end as cantidad from nominaespecial n inner join CONCEPTOS c on n.Con_Nom = c.Num_Con where orden = " & arrCon(8) & " and n.Emp_Nom = e.cveEmpleado),  '') as c8, " & _
                "isnull((Select case c.Efecto when 'P'  then n.Per_Nom when 'D' then n.Ded_Nom end as cantidad from nominaespecial n inner join CONCEPTOS c on n.Con_Nom = c.Num_Con where orden = " & arrCon(9) & " and n.Emp_Nom = e.cveEmpleado),  '') as c9, " & _
                "isnull((Select case c.Efecto when 'P'  then n.Per_Nom when 'D' then n.Ded_Nom end as cantidad from nominaespecial n inner join CONCEPTOS c on n.Con_Nom = c.Num_Con where orden = " & arrCon(10) & " and n.Emp_Nom = e.cveEmpleado),  '') as c10, " & _
                "isnull((Select case c.Efecto when 'P'  then n.Per_Nom when 'D' then n.Ded_Nom end as cantidad from nominaespecial n inner join CONCEPTOS c on n.Con_Nom = c.Num_Con where orden = " & arrCon(11) & " and n.Emp_Nom = e.cveEmpleado),  '') as c11, " & _
                "isnull((Select case c.Efecto when 'P'  then n.Per_Nom when 'D' then n.Ded_Nom end as cantidad from nominaespecial n inner join CONCEPTOS c on n.Con_Nom = c.Num_Con where orden = " & arrCon(12) & " and n.Emp_Nom = e.cveEmpleado),  '') as c12, " & _
                "isnull((Select case c.Efecto when 'P'  then n.Per_Nom when 'D' then n.Ded_Nom end as cantidad from nominaespecial n inner join CONCEPTOS c on n.Con_Nom = c.Num_Con where orden = " & arrCon(13) & " and n.Emp_Nom = e.cveEmpleado),  '') as c13, " & _
                "isnull((Select case c.Efecto when 'P'  then n.Per_Nom when 'D' then n.Ded_Nom end as cantidad from nominaespecial n inner join CONCEPTOS c on n.Con_Nom = c.Num_Con where orden = " & arrCon(14) & " and n.Emp_Nom = e.cveEmpleado),  '') as c14, " & _
                "isnull((Select case c.Efecto when 'P'  then n.Per_Nom when 'D' then n.Ded_Nom end as cantidad from nominaespecial n inner join CONCEPTOS c on n.Con_Nom = c.Num_Con where orden = " & arrCon(15) & " and n.Emp_Nom = e.cveEmpleado),  '') as c15,  " & _
                "ISNULL((Select SUM(Per_Nom) as percepciones from nominaespecial n inner join conceptos c on n.con_nom = c.num_con where n.Emp_Nom = e.cveEmpleado and (Select count(CONCEPTO) AS NUM_CON from TMPconcepto inner join conceptos on tmpconcepto.concepto=conceptos.num_con) >15 and c.orden>=" & arrCon(16) & " and c.Num_Con < 50), ' ') percepciones, " & _
                "ISNULL((Select SUM(ded_Nom) as deducciones from nominaespecial n inner join conceptos c on n.con_nom = c.num_con where n.Emp_Nom = e.cveEmpleado and (Select count(CONCEPTO) AS NUM_CON from TMPconcepto inner join conceptos on tmpconcepto.concepto=conceptos.num_con )>15 and c.orden>=" & arrCon(16) & " and c.Num_Con > 50), ' ') deducciones, " & _
                "(isnull((Select SUM(isnull(per_nom, 0)) from nominaespecial where Emp_Nom = e.cveEmpleado and Con_Nom < 50), 0) - isnull((Select SUM(isnull(ded_nom, 0)) from nominaespecial where Emp_Nom = e.cveEmpleado and Con_Nom >= 50), 0)) totalEmp " & _
                "from EMPLEADOS e " & _
                "inner join deptosnom d on e.departamento = d.cveDepartamento " & _
                "where e.cveEmpleado in (Select Emp_Nom from nominaespecial) " & _
                "order by  d.cveDepartamento, e.cveEmpleado"
                arListadoNom.lblTitulo = txtTitulo
    End If
    arListadoNom.Field2 = txtSem
    arListadoNom.Field48 = FuncionesGlobales.AñoServidor
    Dim varSalto
    If IsNull(RSCONFIG!Saltolistadonomina) Then varSalto = 1 Else varSalto = RSCONFIG!Saltolistadonomina
    RSCONFIG.Close
    If varSalto = 1 Then
        arListadoNom.GroupHeader3.GrpKeepTogether = ddGrpAll
    Else
        arListadoNom.GroupHeader3.GrpKeepTogether = ddGrpFirstDetail
    End If
    arListadoNom.Show
End Sub

Private Sub Form_Load()
'    On Error GoTo error
'    Set rsvwNomina2 = New ADODB.Recordset
'    Set rsNomEspecial = New ADODB.Recordset
'    Set rsDepartamentos = New ADODB.Recordset
'    Set rsCuantos = New ADODB.Recordset
'    rsvwNomina2.Open "select * from vwnomina2contareas order by emp_nom", de.cn, adOpenKeyset, adLockReadOnly
'    rsNomEspecial.Open "select * from vwnomina2 order by emp_nom", de.cn, adOpenKeyset, adLockPessimistic
'    rsDepartamentos.Open "select * from departamentos order by num_dep", de.cn, adOpenKeyset, adLockReadOnly
'    rsCuantos.Open "select * from nomespecial order by num_list", de.cn, adOpenKeyset, adLockReadOnly
'    Exit Sub
'
'error:
'    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub OptEspecial_Click()
txtTitulo.Enabled = True
End Sub

Private Sub OptNormal_Click()
txtTitulo = ""
txtTitulo.Enabled = False

End Sub

Private Sub txtsem_KeyPress(KeyAscii As Integer)
    Dim intNumero As Integer
    Select Case KeyAscii
        Case 8
            Exit Sub
        Case 13
        Command1.SetFocus
        Case 27
            Unload Me
        Case Is < Asc("0"), Is > Asc("9")
            MsgBox "El valor debe ser numerico", vbCritical, "nomina"
            KeyAscii = 0
        
    End Select
End Sub
