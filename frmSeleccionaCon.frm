VERSION 5.00
Object = "{F856EC8B-F03C-4515-BDC6-64CBD617566A}#8.0#0"; "fpSPR80.OCX"
Begin VB.Form frmSeleccionaCon 
   BackColor       =   &H80000001&
   Caption         =   "Selección de conceptos"
   ClientHeight    =   4575
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   6735
   LinkTopic       =   "Form1"
   ScaleHeight     =   4575
   ScaleWidth      =   6735
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdGraba 
      BackColor       =   &H00C0FFFF&
      Caption         =   "Guardar"
      CausesValidation=   0   'False
      Height          =   690
      Left            =   150
      Picture         =   "frmSeleccionaCon.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   75
      Width           =   720
   End
   Begin FPSpreadADO.fpSpread sprCon 
      Height          =   3540
      Left            =   150
      TabIndex        =   0
      Top             =   825
      Width           =   6465
      _Version        =   524288
      _ExtentX        =   11404
      _ExtentY        =   6244
      _StockProps     =   64
      DisplayRowHeaders=   0   'False
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      MaxCols         =   4
      MaxRows         =   1
      ScrollBars      =   2
      SpreadDesigner  =   "frmSeleccionaCon.frx":0442
   End
End
Attribute VB_Name = "frmSeleccionaCon"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdGraba_Click()
    Dim respuesta As String
    respuesta = MsgBox("El registro de conceptos para capturar un periodo especial eliminará LA NOMINA ESPECIAL CAPTURADA y los CONCEPTOS que se capturaron anteriormente," & vbCrLf & " ¿Desea guardar la información? ", vbYesNo + vbQuestion)
    If respuesta <> vbYes Then Exit Sub
    de.cn.Execute "delete from tmpconcepto"
    de.cn.Execute "DELETE  FROM NOMINAESPECIAL"
    Dim i As Integer
    For i = 1 To sprCon.MaxRows
        sprCon.Row = i
        sprCon.Col = 4
        If sprCon.Value = 1 Then
            sprCon.Col = 1
            de.cn.Execute "Insert into tmpConcepto values( " & sprCon.Text & ")"
        End If
    Next i
    MsgBox "Registros insertados correctamente", vbInformation
End Sub

Private Sub Form_Load()
    sprCon.MaxRows = 0
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    rs.Open "Select num_con, des_con, case efecto when 'P' then 'PERCEPCIÓN' else 'DEDUCCIÓN' end as efecto, isnull(tmp.concepto, 0) as especial from conceptos c left join tmpCOncepto tmp on c.num_con = tmp.concepto ", de.cn, adOpenStatic, adLockReadOnly
    rs.MoveFirst
    Do While Not rs.EOF
       sprCon.MaxRows = sprCon.MaxRows + 1
       sprCon.Row = sprCon.MaxRows
       sprCon.Col = 1
       sprCon.Text = rs!Num_Con
       sprCon.Col = 2
       sprCon.Text = rs!DES_con
       sprCon.Col = 3
       sprCon.Text = rs!Efecto
       sprCon.Col = 4
       If rs!especial = 0 Then sprCon.Value = 0 Else sprCon.Value = 1
       rs.MoveNext
    Loop
End Sub
