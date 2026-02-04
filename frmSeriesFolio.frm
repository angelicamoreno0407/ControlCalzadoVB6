VERSION 5.00
Object = "{F856EC8B-F03C-4515-BDC6-64CBD617566A}#8.0#0"; "fpSPR80.OCX"
Begin VB.Form frmSeriesFolio 
   BackColor       =   &H00BF6624&
   Caption         =   "Series y folios"
   ClientHeight    =   5655
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   8475
   LinkTopic       =   "Form1"
   ScaleHeight     =   5655
   ScaleWidth      =   8475
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton btnSalir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Salir"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   0
      Picture         =   "frmSeriesFolio.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   10
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnAgregaRen 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Agregar Renglón"
      Height          =   960
      Left            =   5820
      Picture         =   "frmSeriesFolio.frx":051B
      Style           =   1  'Graphical
      TabIndex        =   9
      Top             =   1200
      Width           =   1275
   End
   Begin VB.TextBox txtFolioI 
      Alignment       =   2  'Center
      Height          =   315
      Left            =   4800
      TabIndex        =   5
      Top             =   1740
      Width           =   795
   End
   Begin VB.TextBox txtSerie 
      Alignment       =   2  'Center
      Height          =   315
      Left            =   2520
      TabIndex        =   4
      Top             =   1740
      Width           =   1155
   End
   Begin VB.TextBox txtTipo 
      Alignment       =   2  'Center
      Height          =   315
      Left            =   960
      TabIndex        =   3
      Top             =   1740
      Width           =   795
   End
   Begin VB.ComboBox cboDocumento 
      Height          =   315
      ItemData        =   "frmSeriesFolio.frx":0D2B
      Left            =   1440
      List            =   "frmSeriesFolio.frx":0D38
      TabIndex        =   1
      Top             =   1200
      Width           =   2655
   End
   Begin FPSpreadADO.fpSpread sprDet 
      Height          =   2835
      Left            =   420
      TabIndex        =   0
      Top             =   2220
      Width           =   7455
      _Version        =   524288
      _ExtentX        =   13150
      _ExtentY        =   5001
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
      MaxCols         =   6
      MaxRows         =   1
      SpreadDesigner  =   "frmSeriesFolio.frx":0D5F
   End
   Begin VB.Label Label4 
      BackStyle       =   0  'Transparent
      Caption         =   "Folio inicial:"
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   3900
      TabIndex        =   8
      Top             =   1800
      Width           =   855
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "Serie:"
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   2040
      TabIndex        =   7
      Top             =   1800
      Width           =   435
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "Tipo:"
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   480
      TabIndex        =   6
      Top             =   1740
      Width           =   435
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Documento:"
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   480
      TabIndex        =   2
      Top             =   1200
      Width           =   855
   End
End
Attribute VB_Name = "frmSeriesFolio"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub MuestraDatos()
    Dim r As Integer
    Dim rs As adodb.Recordset
    Set rs = New adodb.Recordset
    
    sprDet.MaxRows = 0
    
    rs.Open "select * from seriesyfolios where documento = '" & cboDocumento.Text & "'", de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        With sprDet
            .MaxRows = rs.RecordCount
            rs.MoveFirst
            r = 1
            Do While Not rs.EOF
                .Row = r
                
                .Col = 1: .Text = rs!documento
                .Col = 2: .Text = rs!TIPO
                .Col = 3: .Text = rs!serie
                .Col = 4: .Text = rs!folioactual
                
                rs.MoveNext
                r = r + 1
            Loop
        End With
    End If
End Sub

Private Sub btnAgregaRen_Click()
    On Error GoTo error
    Dim rs As adodb.Recordset
    Set rs = New adodb.Recordset
    
    If Trim(cboDocumento.Text) = "" Then MsgBox "Indique el documento", vbCritical, "Mensaje": cboDocumento.SetFocus: Exit Sub
    If Trim(txtTipo) = "" Then MsgBox "Indique el tipo ", vbCritical, "Mensaje": txtTipo.SetFocus: Exit Sub
    If Trim(txtSerie) = "" Then MsgBox "Indique la serie", vbCritical, "Mensaje": txtSerie.SetFocus: Exit Sub
    If Trim(txtFolioI) = "" Then MsgBox "Indique el folio inicial", vbCritical, "Mensaje": txtFolioI.SetFocus: Exit Sub
    
    rs.Open "select * from seriesyfolios where documento = '" & cboDocumento.Text & "' and tipo = '" & Trim(txtTipo) & "' and serie = '" & Trim(txtSerie) & "'", de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then MsgBox "Ya existe un registro con el mismo tipo de documento, tipo y serie", vbCritical, "Mensaje": Exit Sub
    
    de.cn.Execute "insert seriesyfolios values('" & cboDocumento.Text & "', '" & Trim(txtTipo) & "', '" & Trim(txtSerie) & "', " & Val(txtFolioI) & ")"
    
    MuestraDatos
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnSalir_Click()
    Unload Me
End Sub

Private Sub cboDocumento_Click()
    MuestraDatos
    txtTipo.SetFocus
End Sub

Private Sub cboDocumento_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtTipo.SetFocus: KeyAscii = 0: Exit Sub
    KeyAscii = 0
End Sub

Private Sub sprDet_Click(ByVal Col As Long, ByVal Row As Long)
    On Error GoTo error
    Dim varSerie As String
    Dim varTipo As String
    Dim varDocumento As String
    Dim rs As adodb.Recordset
    Dim varFolio As Double
    
    Set rs = New adodb.Recordset
            
    Select Case Col
        Case 5  ' ACTUALIZAR
            With sprDet
                .Row = Row
                .Col = 1: varDocumento = Trim(.Text)
                .Col = 2: varTipo = Trim(.Text)
                .Col = 3: varSerie = Trim(.Text)
                .Col = 4: varFolio = Val(Format(.Text))
            End With
            
            de.cn.Execute "UPDATE seriesyfolios set folioactual = " & varFolio & " where documento = '" & varDocumento & "' and tipo = '" & varTipo & "' and serie = '" & varSerie & "'"
            MsgBox "Folio actualizado con éxito", vbInformation, "Mensaje"
        Case 6  ' BORRAR
            With sprDet
                .Row = Row
                .Col = 1: varDocumento = Trim(.Text)
                .Col = 2: varTipo = Trim(.Text)
                .Col = 3: varSerie = Trim(.Text)
                
                rs.Open "select * from encfacturas where tipo = '" & varTipo & "' and serie = '" & varSerie & "'", de.cn, adOpenKeyset, adLockReadOnly
                If rs.RecordCount > 0 Then MsgBox "Existe facturas con este tipo de documento y serie por lo que no se permite su eliminación", vbCritical, "Mensaje": Exit Sub
            End With
    
            de.cn.Execute "delete seriesyfolios where documento = '" & varDocumento & "' and tipo = '" & varTipo & "' and serie = '" & varSerie & "'"
    End Select
    
    MuestraDatos
    
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtFolioI_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then btnAgregaRen.SetFocus
End Sub

Private Sub txtSerie_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtFolioI.SetFocus
End Sub

Private Sub txtTipo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtSerie.SetFocus
End Sub
