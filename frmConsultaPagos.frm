VERSION 5.00
Object = "{F856EC8B-F03C-4515-BDC6-64CBD617566A}#8.0#0"; "fpSPR80.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmConsultaPagos 
   BackColor       =   &H00BF6624&
   Caption         =   "Consulta de  Pagos a Proveedores"
   ClientHeight    =   8460
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   20685
   LinkTopic       =   "Form1"
   ScaleHeight     =   8460
   ScaleWidth      =   20685
   StartUpPosition =   3  'Windows Default
   Begin VB.TextBox txtProveedor 
      Height          =   390
      Left            =   150
      TabIndex        =   8
      Top             =   1725
      Width           =   2490
   End
   Begin VB.OptionButton optDocumentos 
      BackColor       =   &H00BF6624&
      Caption         =   "Documentos"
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
      Height          =   240
      Left            =   300
      TabIndex        =   2
      Top             =   375
      Value           =   -1  'True
      Width           =   1740
   End
   Begin VB.OptionButton optPagos 
      BackColor       =   &H00BF6624&
      Caption         =   "Pagos"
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
      Height          =   240
      Left            =   11925
      TabIndex        =   1
      Top             =   375
      Width           =   1740
   End
   Begin VB.TextBox txtProveedorP 
      Enabled         =   0   'False
      Height          =   390
      Left            =   11850
      TabIndex        =   0
      Top             =   1725
      Width           =   2490
   End
   Begin MSComCtl2.DTPicker dtpAlP 
      Height          =   315
      Left            =   13500
      TabIndex        =   3
      Top             =   975
      Width           =   1515
      _ExtentX        =   2672
      _ExtentY        =   556
      _Version        =   393216
      Enabled         =   0   'False
      Format          =   67960833
      CurrentDate     =   44253
   End
   Begin MSComCtl2.DTPicker dtpDelP 
      Height          =   315
      Left            =   11850
      TabIndex        =   4
      Top             =   975
      Width           =   1515
      _ExtentX        =   2672
      _ExtentY        =   556
      _Version        =   393216
      Enabled         =   0   'False
      Format          =   67960833
      CurrentDate     =   44253
   End
   Begin MSComCtl2.DTPicker dtpAl 
      Height          =   315
      Left            =   1875
      TabIndex        =   5
      Top             =   975
      Width           =   1515
      _ExtentX        =   2672
      _ExtentY        =   556
      _Version        =   393216
      Format          =   67960833
      CurrentDate     =   44253
   End
   Begin MSComCtl2.DTPicker dtpDel 
      Height          =   315
      Left            =   225
      TabIndex        =   6
      Top             =   975
      Width           =   1515
      _ExtentX        =   2672
      _ExtentY        =   556
      _Version        =   393216
      Format          =   67960833
      CurrentDate     =   44253
   End
   Begin FPSpreadADO.fpSpread fpDocs 
      Height          =   5565
      Left            =   150
      TabIndex        =   7
      Top             =   2475
      Width           =   11565
      _Version        =   524288
      _ExtentX        =   20399
      _ExtentY        =   9816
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
      MaxCols         =   10
      MaxRows         =   1
      SpreadDesigner  =   "frmConsultaPagos.frx":0000
   End
   Begin FPSpreadADO.fpSpread fpPagos 
      Height          =   5565
      Left            =   11850
      TabIndex        =   9
      Top             =   2475
      Width           =   8565
      _Version        =   524288
      _ExtentX        =   15108
      _ExtentY        =   9816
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
      SpreadDesigner  =   "frmConsultaPagos.frx":063D
   End
   Begin VB.Label Label1 
      BackColor       =   &H00BF6624&
      Caption         =   "Proveedor"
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
      Height          =   240
      Left            =   150
      TabIndex        =   15
      Top             =   1425
      Width           =   1140
   End
   Begin VB.Label Label4 
      BackColor       =   &H00BF6624&
      Caption         =   "Del"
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
      Height          =   240
      Left            =   300
      TabIndex        =   14
      Top             =   750
      Width           =   1215
   End
   Begin VB.Label Label5 
      BackColor       =   &H00BF6624&
      Caption         =   "Al"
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
      Height          =   240
      Left            =   1950
      TabIndex        =   13
      Top             =   750
      Width           =   1215
   End
   Begin VB.Label Label9 
      BackColor       =   &H00BF6624&
      Caption         =   "Del"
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
      Height          =   240
      Left            =   11925
      TabIndex        =   12
      Top             =   750
      Width           =   1215
   End
   Begin VB.Label Label10 
      BackColor       =   &H00BF6624&
      Caption         =   "Al"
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
      Height          =   240
      Left            =   13575
      TabIndex        =   11
      Top             =   750
      Width           =   1215
   End
   Begin VB.Label Label8 
      BackColor       =   &H00BF6624&
      Caption         =   "Proveedor"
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
      Height          =   240
      Left            =   11850
      TabIndex        =   10
      Top             =   1425
      Width           =   1140
   End
End
Attribute VB_Name = "frmConsultaPagos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub dtpAl_Change()
If optDocumentos Then
buscar
End If
End Sub

Private Sub dtpAlP_Change()
If optPagos Then
buscar
End If

End Sub

Private Sub dtpDel_Change()
If optDocumentos Then
buscar
End If
End Sub

Private Sub dtpDelP_Change()
If optPagos Then
buscar
End If
End Sub

Private Sub Form_Load()
dtpDel = Date
dtpAl = Date
dtpDelP = Date
dtpAlP = Date
buscar
End Sub

Private Sub fpDocs_Click(ByVal Col As Long, ByVal Row As Long)
If optDocumentos Then
    fpPagos.MaxRows = 0
    
    fpDocs.Col = 10
    
    fpDocs.Row = Row
    Dim rsb As ADODB.Recordset
    Set rsb = New ADODB.Recordset
    Dim r
    If fpDocs.Text <> "" Then
        rsb.Open "Select * from vwabonosprov where folioabono=" & fpDocs.Text & " order by fecha", de.cn, adOpenKeyset, adLockReadOnly
        With Me.fpPagos
        .MaxRows = rsb.RecordCount
        For r = 1 To rsb.RecordCount
            
            .Row = r
            .Col = 1: .Text = rsb!folioabono
            .Col = 2: .Text = rsb!Fecha
            .Col = 3: .Text = rsb!Proveedor
            .Col = 4: .Text = rsb!Concepto
            .Col = 5: .Text = rsb!Referencias
            .Col = 6: .Text = Format(rsb!Abonototal, "#,##0.00")
            
            rsb.MoveNext
        Next r
        End With
        rsb.Close
    End If
End If
End Sub

Private Sub fpPagos_Click(ByVal Col As Long, ByVal Row As Long)
If optPagos Then
    fpDocs.MaxRows = 0
    
    fpPagos.Col = 1
    fpPagos.Row = Row
    Dim rsb As ADODB.Recordset
    Set rsb = New ADODB.Recordset
    Dim r
    
        rsb.Open "Select * from vwcargosprov where folioabono=" & fpPagos.Text & " order by foliocargo", de.cn, adOpenKeyset, adLockReadOnly
        With Me.fpDocs
        .MaxRows = rsb.RecordCount
        For r = 1 To rsb.RecordCount
            
            .Row = r
            .Col = 1: .Text = rsb!foliocargo
            .Col = 2: .Text = rsb!Fecha
            .Col = 3: .Text = rsb!Proveedor
            .Col = 4: .Text = rsb!Concepto
            .Col = 5: .Text = rsb!referencia
            .Col = 6: .Text = Format(rsb!monto, "#,##0.00#")
            .Col = 7: .Text = Format(rsb!saldo, "#,##0.00#")
            .Col = 8: If IsNull(rsb!contrarecibo) Then .Text = "" Else .Text = rsb!contrarecibo
            .Col = 9
            If IsNull(rsb!Estatus) Then
                
                .Text = ""
            Else
                If rsb!Estatus = 1 Then .Text = "SI" Else .Text = "NO"
                
            
            End If
            
            .Col = 10: If IsNull(rsb!folioabono) Then .Text = "" Else .Text = rsb!folioabono
    
            
            rsb.MoveNext
        Next r
        End With
        rsb.Close
   
End If
End Sub

Private Sub txtProveedor_Change()
    buscar
End Sub

Private Sub txtProveedorP_Change()
    buscar
End Sub

Sub buscar()
    Dim rs As New ADODB.Recordset
    Dim i As Integer
    If Me.optDocumentos Then
        rs.Open "SELECT * FROM vwcargosprov   WHERE  proveedor like '%" & Me.txtProveedor & "%' AND fecha BETWEEN '" & FechaFormatoSQL(Me.dtpDel) & "' AND '" & FechaFormatoSQL(Me.dtpAl) & "'", de.cn, adOpenKeyset, adLockReadOnly
        
        With Me.fpDocs
            .MaxRows = rs.RecordCount
            For i = 1 To .MaxRows
                .Row = i
                .Col = 1: .Text = rs!foliocargo
                .Col = 2: .Text = rs!Fecha
                .Col = 3: .Text = rs!Proveedor
                .Col = 4: .Text = rs!Concepto
                .Col = 5: .Text = rs!referencia
                .Col = 6: .Text = Format(rs!monto, "#,##0.00#")
                .Col = 7: .Text = Format(rs!saldo, "#,##0.00#")
                .Col = 8: If IsNull(rs!contrarecibo) Then .Text = "" Else .Text = rs!contrarecibo
                .Col = 9
                If IsNull(rs!Estatus) Then
                    
                    .Text = ""
                Else
                    If rs!Estatus = 1 Then .Text = "SI" Else .Text = "NO"
                    
                
                End If
                
                .Col = 10: If IsNull(rs!folioabono) Then .Text = "" Else .Text = rs!folioabono

                rs.MoveNext
            Next
        End With
    Else
        rs.Open "SELECT * FROM vwabonosprov p  WHERE  proveedor like '%" & Me.txtProveedorP & "%' AND fecha BETWEEN '" & FechaFormatoSQL(Me.dtpDelP) & "' AND '" & FechaFormatoSQL(Me.dtpAlP) & "'", de.cn, adOpenKeyset, adLockReadOnly
        
        With Me.fpPagos
            .MaxRows = rs.RecordCount
            For i = 1 To .MaxRows
                .Row = i
                .Col = 1: .Text = rs!folioabono
                .Col = 2: .Text = rs!Fecha
                .Col = 3: .Text = rs!Proveedor
                .Col = 4: .Text = rs!Concepto
                .Col = 5: .Text = rs!Referencias
                .Col = 6: .Text = Format(rs!Abonototal, "#,##0.00")
                rs.MoveNext
            Next
        End With
    End If
End Sub
Private Sub optDocumentos_Click()
    If Me.optDocumentos Then
        Me.dtpAl.Enabled = True
        Me.dtpDel.Enabled = True
        Me.txtProveedor.Enabled = True
        Me.dtpAlP.Enabled = False
        Me.dtpDelP.Enabled = False
        Me.txtProveedorP.Enabled = False
        Me.txtProveedorP = ""
        Me.fpPagos.MaxRows = 0
        buscar
    End If
End Sub

Private Sub optPagos_Click()
    If Me.optPagos Then
        Me.dtpAl.Enabled = False
        Me.dtpDel.Enabled = False
        Me.txtProveedor.Enabled = False
        Me.dtpAlP.Enabled = True
        Me.dtpDelP.Enabled = True
        Me.txtProveedorP.Enabled = True
        Me.txtProveedor = ""
        Me.fpDocs.MaxRows = 0
        buscar
    End If
End Sub

