VERSION 5.00
Object = "{F856EC8B-F03C-4515-BDC6-64CBD617566A}#8.0#0"; "fpSPR80.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmConsultaRelacionComisiones 
   BackColor       =   &H00BF6624&
   Caption         =   "Relación de ventas"
   ClientHeight    =   9120
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   14130
   LinkTopic       =   "Form1"
   ScaleHeight     =   9120
   ScaleWidth      =   14130
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton btnSalir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Salir"
      CausesValidation=   0   'False
      Height          =   750
      Left            =   760
      Picture         =   "frmConsultaRelacionComisiones.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   14
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnMomstrar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Mostrar Fac."
      CausesValidation=   0   'False
      Height          =   810
      Left            =   12300
      Picture         =   "frmConsultaRelacionComisiones.frx":051B
      Style           =   1  'Graphical
      TabIndex        =   13
      Top             =   2250
      Visible         =   0   'False
      Width           =   1035
   End
   Begin VB.CommandButton btnBuscar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "&Buscar"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   8475
      Picture         =   "frmConsultaRelacionComisiones.frx":0978
      Style           =   1  'Graphical
      TabIndex        =   12
      Top             =   2325
      Width           =   735
   End
   Begin VB.Frame Frame4 
      BackColor       =   &H8000000D&
      Caption         =   "Movimientos "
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
      Height          =   765
      Left            =   300
      TabIndex        =   7
      Top             =   915
      Width           =   4185
      Begin MSComCtl2.DTPicker dtpDel 
         Height          =   320
         Left            =   690
         TabIndex        =   8
         Top             =   330
         Width           =   1365
         _ExtentX        =   2408
         _ExtentY        =   556
         _Version        =   393216
         Format          =   67371009
         CurrentDate     =   41120
      End
      Begin MSComCtl2.DTPicker dtpAl 
         Height          =   320
         Left            =   2520
         TabIndex        =   9
         Top             =   330
         Width           =   1365
         _ExtentX        =   2408
         _ExtentY        =   556
         _Version        =   393216
         Format          =   67371009
         CurrentDate     =   41120
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "del"
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   255
         TabIndex        =   11
         Top             =   375
         Width           =   360
      End
      Begin VB.Label Label2 
         BackStyle       =   0  'Transparent
         Caption         =   "al"
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   2190
         TabIndex        =   10
         Top             =   390
         Width           =   285
      End
   End
   Begin VB.Frame fraClientes 
      BackColor       =   &H8000000D&
      Caption         =   "Vendedores"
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
      Height          =   1095
      Left            =   300
      TabIndex        =   1
      Top             =   1800
      Width           =   4875
      Begin VB.CommandButton btnBuscaCliente 
         BackColor       =   &H00FFFFFF&
         Height          =   330
         Left            =   4020
         Picture         =   "frmConsultaRelacionComisiones.frx":0DD5
         Style           =   1  'Graphical
         TabIndex        =   5
         Top             =   420
         Visible         =   0   'False
         Width           =   375
      End
      Begin VB.TextBox txtCliente 
         Alignment       =   2  'Center
         Height          =   300
         Left            =   3180
         MaxLength       =   10
         TabIndex        =   4
         Top             =   420
         Visible         =   0   'False
         Width           =   735
      End
      Begin VB.OptionButton optUnCte 
         BackColor       =   &H00BF6624&
         Caption         =   "Solo uno "
         ForeColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   1680
         TabIndex        =   3
         Top             =   360
         Width           =   1005
      End
      Begin VB.OptionButton optTodosCtes 
         BackColor       =   &H00BF6624&
         Caption         =   "Todos"
         ForeColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   420
         TabIndex        =   2
         Top             =   360
         Value           =   -1  'True
         Width           =   780
      End
      Begin VB.Label lblCliente 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H8000000E&
         Height          =   255
         Left            =   180
         TabIndex        =   6
         Top             =   780
         Visible         =   0   'False
         Width           =   4455
      End
   End
   Begin FPSpreadADO.fpSpread sprDet 
      Height          =   5340
      Left            =   75
      TabIndex        =   0
      Top             =   3150
      Width           =   13440
      _Version        =   524288
      _ExtentX        =   23707
      _ExtentY        =   9419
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
      MaxCols         =   5
      MaxRows         =   1
      SpreadDesigner  =   "frmConsultaRelacionComisiones.frx":10A5
   End
End
Attribute VB_Name = "frmConsultaRelacionComisiones"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit





Private Sub btnBuscaCliente_Click()
    Dim rsBuscar As ADODB.Recordset
    Set rsBuscar = New ADODB.Recordset
    
    varAyudaCatalogo = "Vendedores"
    frmAyudaCatalogos.Show 1 ' EL 1 ES PARA INDICAR QUE SE ABRA EN MODO MODAL PARA CUANDO SE CIERRE CONTINÚE EJECUTANDO LAS INSTRUCCIÓN SIGUIENTE EN ESTE CÓDIGO
    If Trim(varcveAyuda) = "" Then Exit Sub
    rsBuscar.Open "Select cveVendedor as num_cli, Vendedor as nom_cli from vendedores where cveVendedor  = " & varcveAyuda, de.cn, adOpenKeyset, adLockReadOnly
    If rsBuscar.RecordCount > 0 And Not IsNull(rsBuscar!nom_cli) Then
        txtCliente = rsBuscar!num_cli
        lblCliente.Caption = rsBuscar!nom_cli
        'btnBuscar.SetFocus
    Else
        MsgBox "No existe cliente con esta clave", vbExclamation, "Mensaje"
        txtCliente = ""
        txtCliente.SetFocus
        Exit Sub
    End If
End Sub

Private Sub btnBuscar_Click()
    If dtpDel.Value > dtpAl.Value Then MsgBox "La fecha inicial debe ser menor o igual que la fecha fonal", vbCritical, "Mensaje": Exit Sub
    If optUnCte Then If Trim(txtCliente) = "" Then MsgBox "Indique el Vendedor", vbCritical, "Mensaje": txtCliente.SetFocus: Exit Sub
    
    Dim rs As ADODB.Recordset
    Dim r As Double
    Dim varFiltro As String
    
    Set rs = New ADODB.Recordset
    
    sprDet.MaxRows = 0
    
    varFiltro = " where (fecha >= '" & FechaFormatoSQL(dtpDel.Value) & "' and fecha <= '" & FechaFormatoSQL(dtpAl.Value) & "')"
    
    
    
    If optUnCte Then varFiltro = varFiltro & " and cveVendedor = " & Val(txtCliente)
    
    rs.Open "select distinct folio,fecha,cvevendedor,vendedor,estatus from vwcomisiones " & _
        varFiltro & _
        "order by Fecha", de.cn, adOpenKeyset, adLockReadOnly
    
    If rs.RecordCount > 0 Then
        rs.MoveFirst
        r = 1
        With sprDet
            .MaxRows = rs.RecordCount
            
            Do While Not rs.EOF
                .Row = r
                .Col = 1: .Text = rs!folio
                .Col = 2: .Text = rs!Fecha
                .Col = 3: .Text = rs!cvevendedor
                .Col = 4: .Text = rs!vendedor
                .Col = 5
                
                If rs!Estatus = "A" Then .Text = "Activa": .ForeColor = vbBlack
                If rs!Estatus = "C" Then .Text = "Cancelada": .ForeColor = vbRed
                
                rs.MoveNext
                r = r + 1
            Loop
        End With
    End If
End Sub


Private Sub btnSalir_Click()
    Unload Me
End Sub

Private Sub Form_Load()
    
    dtpDel.Value = Date
    dtpAl.Value = Date
End Sub

Private Sub optTodosCtes_Click()
    txtCliente.Visible = False
    lblCliente.Visible = False
    btnBuscaCliente.Visible = False
End Sub

Private Sub optUnCte_Click()
    txtCliente.Visible = True
    lblCliente.Visible = True
    btnBuscaCliente.Visible = True
    
    txtCliente = ""
    lblCliente = ""
    txtCliente.SetFocus
End Sub



Private Sub sprDet_DblClick(ByVal Col As Long, ByVal Row As Long)
    With sprDet
        .Row = Row
        
        .Col = 1: varFolioAyuda = Val(.Text)
    End With
    
    Unload Me
End Sub

Private Sub txtCliente_Change()
    lblCliente = ""
End Sub

Private Sub txtCliente_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If KeyAscii = 13 Then
        If Trim(txtCliente) = "" Then
            btnBuscaCliente.SetFocus
            btnBuscaCliente_Click
            Exit Sub
        End If
        txtCliente_Validate True
        Exit Sub
    End If
    
    ValidaSoloEntero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtCliente_Validate(Cancel As Boolean)
    On Error GoTo error
    Dim rsBuscar As ADODB.Recordset
    Set rsBuscar = New ADODB.Recordset
    
    
    If Trim(txtCliente) <> "" Then
        If Not IsNumeric(txtCliente) Then
            MsgBox "La clave del cliente debe ser numérica", vbExclamation, "Mensaje"
            txtCliente.SetFocus
            Exit Sub
        End If
        
        rsBuscar.Open "Select cveVendedor as num_cli, Vendedor as nom_cli from vendedores where cveVendedor = " & Trim(txtCliente), de.cn, adOpenKeyset, adLockReadOnly
        If rsBuscar.RecordCount > 0 And Not IsNull(rsBuscar) Then
            lblCliente.Caption = rsBuscar!nom_cli
            'btnBuscar.SetFocus
        Else
            MsgBox "No existe vendedor con esta clave", vbExclamation, "Mensaje"
            txtCliente = ""
            txtCliente.SetFocus
            Exit Sub
        End If
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

