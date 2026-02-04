VERSION 5.00
Object = "{F856EC8B-F03C-4515-BDC6-64CBD617566A}#8.0#0"; "fpSPR80.OCX"
Begin VB.Form frmAplicarODC 
   BackColor       =   &H00BF6624&
   Caption         =   "Concluir ODC"
   ClientHeight    =   8190
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   14250
   LinkTopic       =   "Form1"
   ScaleHeight     =   8190
   ScaleWidth      =   14250
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame2 
      BackColor       =   &H00BF6624&
      Height          =   975
      Left            =   480
      TabIndex        =   7
      Top             =   240
      Width           =   4695
      Begin VB.TextBox txtExplosion 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   24
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   675
         Left            =   2760
         TabIndex        =   8
         Top             =   240
         Width           =   1815
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "Explosión"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   24
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   495
         Left            =   240
         TabIndex        =   9
         Top             =   360
         Width           =   2535
      End
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00BF6624&
      Caption         =   "Estatus"
      ForeColor       =   &H00FFFFFF&
      Height          =   975
      Left            =   5160
      TabIndex        =   3
      Top             =   240
      Width           =   4815
      Begin VB.OptionButton optActivas 
         BackColor       =   &H00BF6624&
         Caption         =   "Activas"
         ForeColor       =   &H00FFFFFF&
         Height          =   495
         Left            =   1320
         TabIndex        =   6
         Top             =   240
         Width           =   1095
      End
      Begin VB.OptionButton optConcluidas 
         BackColor       =   &H00BF6624&
         Caption         =   "Concluidas"
         ForeColor       =   &H00FFFFFF&
         Height          =   495
         Left            =   2640
         TabIndex        =   5
         Top             =   240
         Width           =   1215
      End
      Begin VB.OptionButton optTodas 
         BackColor       =   &H00BF6624&
         Caption         =   "Todas"
         ForeColor       =   &H00FFFFFF&
         Height          =   495
         Left            =   120
         TabIndex        =   4
         Top             =   240
         Value           =   -1  'True
         Width           =   1095
      End
   End
   Begin VB.CommandButton btnConcluirTodas 
      Caption         =   "Concluir todas"
      Height          =   735
      Left            =   3960
      TabIndex        =   2
      Top             =   1440
      Width           =   2535
   End
   Begin VB.CommandButton btnMostrar 
      BackColor       =   &H00C0C0C0&
      Height          =   735
      Left            =   480
      Picture         =   "frmAplicarODC.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   1440
      Width           =   3135
   End
   Begin FPSpreadADO.fpSpread sprODCGen 
      Height          =   5415
      Left            =   360
      TabIndex        =   0
      Top             =   2400
      Width           =   13395
      _Version        =   524288
      _ExtentX        =   23627
      _ExtentY        =   9551
      _StockProps     =   64
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      MaxCols         =   5
      MaxRows         =   1
      SpreadDesigner  =   "frmAplicarODC.frx":188A
   End
End
Attribute VB_Name = "frmAplicarODC"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub btnConcluirTodas_Click()
    On Error GoTo error
    Dim motivoC As String
    '  El estatus de C es de Concluidas
    Dim r As Double
    
    If MsgBox("¿Desea CONCLUIR todas la ODC mostradas ?", vbQuestion + vbYesNo + vbDefaultButton2, "¡¡  C O N F I R M A C I O N  !!") = vbNo Then Exit Sub
    motivoC = InputBox("Ingrese el motivo de conclusión:", "Conclusión de ODC", 0, vbOKOnly)
    If Trim(motivoC) = "" Then Exit Sub
    de.cn.BeginTrans
    
    With sprODCGen
        For r = 1 To .MaxRows
            .Row = r
            .Col = 1
            
            de.cn.Execute "update encodcprov set estatus = 'C', motivocancela = '" & motivoC & "' where folioODC = " & Val(.Text)
        Next
    End With
    
    de.cn.CommitTrans
    MsgBox "Datos actualizados corrctamente.", vbCritical, "Error"
    
    btnMostrar_Click
    Exit Sub
    
error:
    de.cn.RollbackTrans
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnMostrar_Click()
    On Error GoTo error
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    Dim r As Double
    Dim varFiltro As String
    
    sprODCGen.MaxRows = 0
    If Trim(txtExplosion) <> "" Then varFiltro = " and explosion= " & txtExplosion & ""
    If optActivas Then varFiltro = varFiltro + " and e.estatus = 'A'"
    If optConcluidas Then varFiltro = varFiltro + "and e.estatus = 'C'"
    
    
    rs.Open "select e.*, p.proveedor " & _
        "from EncODCProv  e " & _
        "inner join proveedores p on e.Proveedor = p.cveproveedor " & _
        "where e.estatus <> 'X' " & " " & varFiltro & " ", de.cn, adOpenKeyset, adLockReadOnly
        
    If rs.RecordCount > 0 Then
        rs.MoveFirst
        
        r = 1
        With sprODCGen
            .MaxRows = rs.RecordCount
            Do While Not rs.EOF
                .Row = r
                
                .Col = 1: .Text = rs!folioodc
                .Col = 2: .Text = rs!Proveedor
                
                If rs!Estatus = "A" Then
                    .Col = .MaxCols
                    .TypeButtonTextColor = vbBlack
                    .TypeButtonText = "CONCLUIR"
                    .Col = 3: .Text = "ACTIVA"
                Else
                    .Col = .MaxCols
                    .TypeButtonTextColor = vbRed
                    .TypeButtonText = "CONCLUIDA"
                    .Col = 3: .Text = "ACTIVAR"
                End If
                
                If rs!tipo = "A" Then
                    .Col = 4: .Text = "AUTOMATICA"
                Else
                    .Col = 4: .Text = "MANUAL"
                End If
                
                r = r + 1
                rs.MoveNext
            Loop
        End With
        
    Else
        MsgBox "No hay información para mostrar", vbCritical, "Mensaje": Exit Sub
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub sprODCGen_ButtonClicked(ByVal Col As Long, ByVal Row As Long, ByVal ButtonDown As Integer)
On Error GoTo error
    Dim varEstatus As String
    Dim motivoC As String
    With sprODCGen
        If Col = .MaxCols Then
            Dim varODC As Double
            Dim rs As ADODB.Recordset
            Set rs = New ADODB.Recordset

            .Row = Row
            .Col = 1: varODC = Val(.Text)
            
            If rs.State = 1 Then rs.Close
            rs.Open "select * from ENCODCPROV where folioodc = " & varODC, de.cn, adOpenKeyset, adLockReadOnly
            
            If rs!Estatus = "C" Then
                 If MsgBox("Desea activar la ODC:  " & Val(varODC) & " ", vbQuestion + vbYesNo + vbDefaultButton2, "¡¡  C O N F I R M A C I O N  !!") = vbNo Then Exit Sub
                .Col = .MaxCols - 1: .Text = ""
                .Col = .MaxCols
                .TypeButtonText = "ACTIVA"
                .TypeButtonTextColor = vbBlack
                motivoC = "  "
                varEstatus = "A"
            Else
                If MsgBox("Desea CONCLUIR la ODC:  " & Val(varODC) & " ", vbQuestion + vbYesNo + vbDefaultButton2, "¡¡  C O N F I R M A C I O N  !!") = vbNo Then Exit Sub
                motivoC = InputBox("Ingrese el motivo:", "Conclusión de ODC", 0, vbOKOnly)
                If Trim(motivoC) = "" Then Exit Sub
                .Col = .MaxCols
                .TypeButtonText = "CONCLUIDA"
                .TypeButtonTextColor = vbRed
                varEstatus = "C"
            End If
            
            de.cn.Execute "update encodcprov set estatus = '" & varEstatus & "', motivoCancela = '" & motivoC & "' where folioODC = " & Val(varODC)
        End If
    End With
    
    txtExplosion.SetFocus
    btnMostrar_Click
    txtExplosion.SetFocus
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtExplosion_Change()
   sprODCGen.MaxRows = 0
End Sub

Private Sub txtExplosion_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If KeyAscii = 13 Then btnMostrar.SetFocus: Exit Sub
       
    ValidaSoloNumero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub





