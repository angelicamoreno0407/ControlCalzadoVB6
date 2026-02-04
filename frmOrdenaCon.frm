VERSION 5.00
Object = "{F856EC8B-F03C-4515-BDC6-64CBD617566A}#8.0#0"; "fpSPR80.OCX"
Begin VB.Form frmOrdenaCon 
   BackColor       =   &H8000000D&
   Caption         =   "Posición de conceptos de nómina"
   ClientHeight    =   10050
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   8850
   LinkTopic       =   "Form1"
   ScaleHeight     =   10050
   ScaleWidth      =   8850
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdGraba 
      BackColor       =   &H00FFFFFF&
      CausesValidation=   0   'False
      Height          =   615
      Left            =   7050
      Picture         =   "frmOrdenaCon.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   2625
      Width           =   645
   End
   Begin VB.CommandButton btnPrimero 
      BackColor       =   &H00FFFFFF&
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
      Height          =   585
      Left            =   7050
      Picture         =   "frmOrdenaCon.frx":0442
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   675
      Width           =   660
   End
   Begin VB.CommandButton btnUltimo 
      BackColor       =   &H00FFFFFF&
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
      Height          =   585
      Left            =   7050
      Picture         =   "frmOrdenaCon.frx":082C
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   1650
      Width           =   660
   End
   Begin FPSpreadADO.fpSpread sprCon 
      Height          =   8940
      Left            =   300
      TabIndex        =   0
      Top             =   600
      Width           =   6315
      _Version        =   524288
      _ExtentX        =   11139
      _ExtentY        =   15769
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
      MaxCols         =   3
      SpreadDesigner  =   "frmOrdenaCon.frx":0C04
   End
   Begin VB.Label Label1 
      BackColor       =   &H8000000D&
      Caption         =   "!IMPORTANTE!. Los conceptos marcados como prestación e interes NO seran visibles en la captura de Nómina"
      ForeColor       =   &H8000000E&
      Height          =   390
      Left            =   450
      TabIndex        =   4
      Top             =   75
      Width           =   6165
   End
End
Attribute VB_Name = "frmOrdenaCon"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim arrActual(3) As String
Dim arrAnterior(3) As String

Private Sub btnPrimero_Click()
    With sprCon
        .Row = .ActiveRow
        If .Row = 1 Then Exit Sub
        .Row = .ActiveRow - 1
        Dim i As Integer
        .Col = 1
        arrAnterior(1) = .Text
        .Col = 2
        arrAnterior(2) = .Text
        .Col = 3
        arrAnterior(3) = .Text
        .Col = 1
        .Text = arrActual(1)
        .Col = 2
        .Text = arrActual(2)
        .Col = 3
        .Text = .ActiveRow - 1
        .Row = .ActiveRow
        .Col = 1
        .Text = arrAnterior(1)
        .Col = 2
        .Text = arrAnterior(2)
        
        .Col = 3
        If arrAnterior(3) < .ActiveRow - 1 Then
        
        .Text = arrAnterior(3)
        Else
        .Text = .ActiveRow
        End If
        .SetActiveCell 2, .ActiveRow - 1
        For i = 1 To sprCon.MaxRows
            sprCon.Row = i
            If sprCon.Row = sprCon.ActiveRow Then
                sprCon.Col = 1
                sprCon.BackColor = &H80C0FF
                sprCon.Col = 2
                sprCon.BackColor = &H80C0FF
                sprCon.Col = 3
                sprCon.BackColor = &H80C0FF
            Else
                sprCon.Col = 1
                sprCon.BackColor = &H80000005
                sprCon.Col = 2
                sprCon.BackColor = &H80000005
                sprCon.Col = 3
                sprCon.BackColor = &H80000005
            End If
        Next i
    End With
End Sub

Private Sub btnUltimo_Click()
    With sprCon
        .Row = .ActiveRow
        If .Row = .MaxRows Then Exit Sub
        .Row = .ActiveRow + 1
        Dim i As Integer
        .Col = 1
        arrAnterior(1) = .Text
        .Col = 2
        arrAnterior(2) = .Text
        .Col = 3
        arrAnterior(3) = .Text
        .Col = 1
        .Text = arrActual(1)
        .Col = 2
        .Text = arrActual(2)
        .Col = 3
        .Text = .ActiveRow + 1
       
        
        .Row = .ActiveRow
        .Col = 1
        .Text = arrAnterior(1)
        .Col = 2
        .Text = arrAnterior(2)
        .Col = 3
        If arrAnterior(3) > .ActiveRow + 1 Then
        
        .Text = arrAnterior(3)
        Else
        .Text = .ActiveRow
        End If
        .SetActiveCell 2, .ActiveRow + 1
        For i = 1 To sprCon.MaxRows
            sprCon.Row = i
            If sprCon.Row = sprCon.ActiveRow Then
                sprCon.Col = 1
                sprCon.BackColor = &H80C0FF
                sprCon.Col = 2
                sprCon.BackColor = &H80C0FF
                sprCon.Col = 3
                sprCon.BackColor = &H80C0FF
            Else
                sprCon.Col = 1
                sprCon.BackColor = &H80000005
                sprCon.Col = 2
                sprCon.BackColor = &H80000005
                sprCon.Col = 3
                sprCon.BackColor = &H80000005
            End If
        Next i
    End With
End Sub


Private Sub cmdGraba_Click()
    Dim Clave, orden As Integer
    
    
    Dim x, ord, i
    For x = 1 To sprCon.MaxRows
        sprCon.Col = 3
        sprCon.Row = x
        ord = sprCon.Text
        For i = x + 1 To sprCon.MaxRows
            sprCon.Col = 3
            sprCon.Row = i
            If ord = sprCon.Text Then
                MsgBox "Existe un ordenamiento Dupoicado. Revise!!"
                Exit Sub
            End If
        Next i
        
    Next x
    
    For i = 1 To sprCon.MaxRows
        sprCon.Row = i
        sprCon.Col = 1
        Clave = Val(sprCon.Text)
        sprCon.Col = 3
        orden = Val(sprCon.Text)
        de.cn.Execute "update conceptos set Orden = " & orden & " where num_con = " & Clave
    Next i
    MsgBox "El órden de los conceptos se ha actualizado correctamente", vbInformation
End Sub
Private Sub checaOrden()
   
End Sub
Private Sub Form_Load()
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    sprCon.MaxRows = 0
    rs.Open "Select * from conceptos   order by orden", de.cn, adOpenStatic, adLockReadOnly
    rs.MoveFirst
    Do While Not rs.EOF
        With sprCon
            .MaxRows = .MaxRows + 1
            .Row = .MaxRows
            .Col = 1
            .Text = rs!Num_Con
            .Col = 2
            .Text = rs!Des_Con
            .Col = 3
            .Text = rs!orden
            rs.MoveNext
        End With
    Loop
End Sub

Private Sub sprCon_Click(ByVal Col As Long, ByVal Row As Long)
    sprCon.Row = sprCon.ActiveRow
    sprCon.Col = 1
    arrActual(1) = sprCon.Text
    sprCon.Col = 2
    arrActual(2) = sprCon.Text
    Dim i As Integer
    For i = 1 To sprCon.MaxRows
        sprCon.Row = i
        If sprCon.Row = sprCon.ActiveRow Then
            sprCon.Col = 1
            sprCon.BackColor = &H80C0FF
            sprCon.Col = 2
            sprCon.BackColor = &H80C0FF
            sprCon.Col = 3
            sprCon.BackColor = &H80C0FF
        Else
            sprCon.Col = 1
            sprCon.BackColor = &H80000005
            sprCon.Col = 2
            sprCon.BackColor = &H80000005
            sprCon.Col = 3
            sprCon.BackColor = &H80000005
        End If
    Next i
End Sub
