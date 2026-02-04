VERSION 5.00
Object = "{F856EC8B-F03C-4515-BDC6-64CBD617566A}#8.0#0"; "fpSPR80.OCX"
Begin VB.Form frmRazonesSociales 
   BackColor       =   &H00BF6624&
   Caption         =   "Razones sociales"
   ClientHeight    =   9375
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   14550
   LinkTopic       =   "Form1"
   ScaleHeight     =   9375
   ScaleWidth      =   14550
   StartUpPosition =   2  'CenterScreen
   Begin VB.CheckBox chkBaja 
      BackColor       =   &H00BF6624&
      Caption         =   "Baja"
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   975
      TabIndex        =   61
      Top             =   8850
      Width           =   915
   End
   Begin VB.CommandButton btnUltimo 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Último"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   11745
      MaskColor       =   &H80000013&
      Picture         =   "frmRazonesSociales.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   60
      Top             =   7875
      Width           =   760
   End
   Begin VB.CommandButton btnPrimero 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Primero"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   9450
      Picture         =   "frmRazonesSociales.frx":08CA
      Style           =   1  'Graphical
      TabIndex        =   59
      Top             =   7875
      Width           =   760
   End
   Begin VB.CommandButton btnAnterior 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Anterior"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   10215
      Picture         =   "frmRazonesSociales.frx":1194
      Style           =   1  'Graphical
      TabIndex        =   58
      Top             =   7875
      Width           =   760
   End
   Begin VB.CommandButton btnSiguiente 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Siguiente"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   10980
      MaskColor       =   &H80000013&
      Picture         =   "frmRazonesSociales.frx":1A5E
      Style           =   1  'Graphical
      TabIndex        =   57
      Top             =   7875
      Width           =   760
   End
   Begin VB.CommandButton btnNuevo 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Nuevo"
      Height          =   735
      Left            =   0
      Picture         =   "frmRazonesSociales.frx":2328
      Style           =   1  'Graphical
      TabIndex        =   56
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnImprimir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Imprimir"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   1575
      MaskColor       =   &H8000000D&
      Picture         =   "frmRazonesSociales.frx":2BF2
      Style           =   1  'Graphical
      TabIndex        =   55
      ToolTipText     =   "Imprimir"
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnSalir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Salir"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   3450
      Picture         =   "frmRazonesSociales.frx":34BC
      Style           =   1  'Graphical
      TabIndex        =   54
      Top             =   0
      Width           =   735
   End
   Begin FPSpreadADO.fpSpread sprDet 
      Height          =   6090
      Left            =   8100
      TabIndex        =   46
      Top             =   1500
      Width           =   5940
      _Version        =   524288
      _ExtentX        =   10478
      _ExtentY        =   10742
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
      MaxCols         =   2
      MaxRows         =   1
      SpreadDesigner  =   "frmRazonesSociales.frx":39D7
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00BF6624&
      Height          =   1890
      Left            =   150
      TabIndex        =   41
      Top             =   6825
      Width           =   6990
      Begin VB.TextBox txtTelefono 
         Height          =   285
         Left            =   1125
         MaxLength       =   60
         TabIndex        =   16
         Top             =   675
         Width           =   5565
      End
      Begin VB.TextBox txtCorreo 
         Height          =   285
         Left            =   1590
         MaxLength       =   250
         TabIndex        =   18
         Top             =   1410
         Width           =   5070
      End
      Begin VB.TextBox txtContacto 
         Height          =   285
         Left            =   1065
         MaxLength       =   60
         TabIndex        =   17
         Top             =   1005
         Width           =   4995
      End
      Begin VB.TextBox txtTransporte 
         Height          =   285
         Left            =   1110
         MaxLength       =   250
         TabIndex        =   15
         Top             =   300
         Width           =   5550
      End
      Begin VB.Label Label13 
         BackStyle       =   0  'Transparent
         Caption         =   "Teléfono.:"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   225
         TabIndex        =   45
         Top             =   675
         Width           =   765
      End
      Begin VB.Label Label11 
         BackStyle       =   0  'Transparent
         Caption         =   "Correo electrónico:"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   225
         TabIndex        =   44
         Top             =   1410
         Width           =   1425
      End
      Begin VB.Label Label10 
         BackStyle       =   0  'Transparent
         Caption         =   "Contacto:"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   225
         TabIndex        =   43
         Top             =   1050
         Width           =   720
      End
      Begin VB.Label Label6 
         BackStyle       =   0  'Transparent
         Caption         =   "Transporte:"
         ForeColor       =   &H00FFFFFF&
         Height          =   180
         Left            =   225
         TabIndex        =   42
         Top             =   300
         Width           =   945
      End
   End
   Begin VB.CommandButton btnGuardar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "&Guardar"
      CausesValidation=   0   'False
      Height          =   750
      Left            =   750
      Picture         =   "frmRazonesSociales.frx":3E5C
      Style           =   1  'Graphical
      TabIndex        =   19
      Top             =   0
      Width           =   800
   End
   Begin VB.CommandButton btnEliminar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "&Eliminar"
      Height          =   750
      Left            =   2325
      Picture         =   "frmRazonesSociales.frx":4447
      Style           =   1  'Graphical
      TabIndex        =   20
      Top             =   0
      Width           =   800
   End
   Begin VB.TextBox txtCliente 
      Alignment       =   2  'Center
      Height          =   285
      Left            =   750
      MaxLength       =   50
      TabIndex        =   0
      Top             =   1005
      Width           =   975
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00BF6624&
      Caption         =   "Datos fiscales"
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
      Height          =   5265
      Left            =   150
      TabIndex        =   21
      Top             =   1425
      Width           =   7875
      Begin VB.TextBox txtRegimen 
         Height          =   285
         Left            =   6180
         MaxLength       =   20
         TabIndex        =   63
         Top             =   4725
         Width           =   1455
      End
      Begin VB.TextBox txtCtaContable 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   5985
         MaxLength       =   20
         TabIndex        =   14
         Top             =   3620
         Width           =   1755
      End
      Begin VB.ComboBox cboUsoCFDI 
         Height          =   315
         Left            =   1425
         TabIndex        =   51
         Top             =   4725
         Width           =   3390
      End
      Begin VB.ComboBox cboFormaPago 
         Height          =   315
         Left            =   1425
         TabIndex        =   49
         Top             =   4350
         Width           =   3390
      End
      Begin VB.ComboBox cboMetodoPago 
         Height          =   315
         Left            =   1275
         TabIndex        =   47
         Top             =   3975
         Width           =   3390
      End
      Begin VB.TextBox txtClave 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   795
         TabIndex        =   1
         Top             =   375
         Width           =   1380
      End
      Begin VB.TextBox txtLocalidad 
         Height          =   285
         Left            =   1125
         MaxLength       =   30
         TabIndex        =   8
         Top             =   2530
         Width           =   5595
      End
      Begin VB.TextBox txtRazonSocial 
         Height          =   285
         Left            =   1500
         MaxLength       =   250
         TabIndex        =   2
         Top             =   765
         Width           =   5175
      End
      Begin VB.TextBox txtCalle 
         Height          =   285
         Left            =   1080
         MaxLength       =   60
         TabIndex        =   4
         Top             =   1470
         Width           =   4995
      End
      Begin VB.TextBox txtColonia 
         Height          =   285
         Left            =   1080
         MaxLength       =   30
         TabIndex        =   7
         Top             =   2175
         Width           =   5595
      End
      Begin VB.TextBox txtCP 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   1320
         MaxLength       =   6
         TabIndex        =   12
         Top             =   3620
         Width           =   1455
      End
      Begin VB.TextBox txtRfc 
         Height          =   285
         Left            =   1080
         MaxLength       =   16
         TabIndex        =   3
         Top             =   1140
         Width           =   2415
      End
      Begin VB.TextBox txtCtaBancaria 
         Alignment       =   2  'Center
         Height          =   285
         Left            =   3975
         MaxLength       =   4
         TabIndex        =   13
         Top             =   3620
         Width           =   855
      End
      Begin VB.TextBox txtCiudad 
         Height          =   285
         Left            =   825
         MaxLength       =   250
         TabIndex        =   11
         Top             =   3255
         Width           =   915
      End
      Begin VB.TextBox txtNumExt 
         Height          =   285
         Left            =   1080
         MaxLength       =   250
         TabIndex        =   5
         Top             =   1810
         Width           =   1035
      End
      Begin VB.TextBox txtNumInt 
         Height          =   285
         Left            =   3000
         MaxLength       =   250
         TabIndex        =   6
         Top             =   1810
         Width           =   1035
      End
      Begin VB.TextBox txtEstado 
         Height          =   285
         Left            =   3825
         TabIndex        =   10
         Top             =   2895
         Width           =   615
      End
      Begin VB.TextBox txtPais 
         Height          =   285
         Left            =   675
         TabIndex        =   9
         Top             =   2895
         Width           =   555
      End
      Begin VB.Label Label21 
         BackStyle       =   0  'Transparent
         Caption         =   "Régimen:"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   5250
         TabIndex        =   64
         Top             =   4755
         Width           =   885
      End
      Begin VB.Label Label16 
         BackStyle       =   0  'Transparent
         Caption         =   "Cta. contable:"
         ForeColor       =   &H00FFFFFF&
         Height          =   180
         Left            =   4950
         TabIndex        =   53
         Top             =   3645
         Width           =   1035
      End
      Begin VB.Label Label15 
         BackStyle       =   0  'Transparent
         Caption         =   "Uso CFDI:"
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   225
         TabIndex        =   52
         Top             =   4800
         Width           =   1125
      End
      Begin VB.Label Label14 
         BackStyle       =   0  'Transparent
         Caption         =   "Forma de pago:"
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   225
         TabIndex        =   50
         Top             =   4425
         Width           =   1125
      End
      Begin VB.Label Label12 
         BackStyle       =   0  'Transparent
         Caption         =   "Método pago:"
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   225
         TabIndex        =   48
         Top             =   4050
         Width           =   1050
      End
      Begin VB.Label Label5 
         BackStyle       =   0  'Transparent
         Caption         =   "Clave:"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   225
         TabIndex        =   39
         Top             =   390
         Width           =   435
      End
      Begin VB.Label Label2 
         BackStyle       =   0  'Transparent
         Caption         =   "Razón Social:"
         ForeColor       =   &H00FFFFFF&
         Height          =   180
         Left            =   240
         TabIndex        =   36
         Top             =   765
         Width           =   1095
      End
      Begin VB.Label lblCal_cli 
         BackStyle       =   0  'Transparent
         Caption         =   "Calle:"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   240
         TabIndex        =   35
         Top             =   1500
         Width           =   495
      End
      Begin VB.Label lblCol_cli 
         BackStyle       =   0  'Transparent
         Caption         =   "Colonia:"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   240
         TabIndex        =   34
         Top             =   2175
         Width           =   675
      End
      Begin VB.Label lblCiu_cli 
         BackStyle       =   0  'Transparent
         Caption         =   "Ciudad:"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   240
         TabIndex        =   33
         Top             =   3300
         Width           =   615
      End
      Begin VB.Label lblPai_cli 
         BackStyle       =   0  'Transparent
         Caption         =   "Pais:"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   240
         TabIndex        =   32
         Top             =   2910
         Width           =   435
      End
      Begin VB.Label lblCop_cli 
         BackStyle       =   0  'Transparent
         Caption         =   "Código postal:"
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   240
         TabIndex        =   31
         Top             =   3645
         Width           =   1095
      End
      Begin VB.Label lblRfc_cli 
         BackStyle       =   0  'Transparent
         Caption         =   "R.F.C.:"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   240
         TabIndex        =   30
         Top             =   1140
         Width           =   615
      End
      Begin VB.Label Label3 
         BackStyle       =   0  'Transparent
         Caption         =   "Estado:"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   3240
         TabIndex        =   29
         Top             =   2910
         Width           =   555
      End
      Begin VB.Label Label4 
         BackStyle       =   0  'Transparent
         Caption         =   "Cta. bancaria:"
         ForeColor       =   &H00FFFFFF&
         Height          =   180
         Left            =   2925
         TabIndex        =   28
         Top             =   3645
         Width           =   1050
      End
      Begin VB.Label Label7 
         BackStyle       =   0  'Transparent
         Caption         =   "Localidad:"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   240
         TabIndex        =   27
         Top             =   2570
         Width           =   795
      End
      Begin VB.Label lblPais 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00E0E0E0&
         Height          =   195
         Left            =   1320
         TabIndex        =   26
         Top             =   2925
         Width           =   1815
      End
      Begin VB.Label lblEstado 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00E0E0E0&
         Height          =   195
         Left            =   4500
         TabIndex        =   25
         Top             =   2925
         Width           =   3675
      End
      Begin VB.Label lblCiudad 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00E0E0E0&
         Height          =   195
         Left            =   1800
         TabIndex        =   24
         Top             =   3300
         Width           =   6075
      End
      Begin VB.Label Label8 
         BackStyle       =   0  'Transparent
         Caption         =   "Num. Ext.:"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   255
         TabIndex        =   23
         Top             =   1850
         Width           =   735
      End
      Begin VB.Label Label9 
         BackStyle       =   0  'Transparent
         Caption         =   "Num. Int.:"
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   2175
         TabIndex        =   22
         Top             =   1850
         Width           =   735
      End
   End
   Begin VB.Label Label19 
      BackStyle       =   0  'Transparent
      Caption         =   "Estatus:"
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
      Height          =   255
      Left            =   150
      TabIndex        =   62
      Top             =   8865
      Width           =   1080
   End
   Begin VB.Label lblIndica 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   405
      Left            =   8025
      TabIndex        =   40
      Top             =   600
      Width           =   2100
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Cliente:"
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
      Height          =   255
      Left            =   150
      TabIndex        =   38
      Top             =   1050
      Width           =   600
   End
   Begin VB.Label lblCliente 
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
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   1800
      TabIndex        =   37
      Top             =   1050
      Width           =   6000
   End
End
Attribute VB_Name = "frmRazonesSociales"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim rsNavega As ADODB.Recordset

Private Sub LlenaUsoCFDI()
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset

    Dim i

    rs.Open "select * from usocfdi order by UsoCFDI", de.cn, adOpenKeyset, adLockReadOnly

    With cboUsoCFDI
        .Clear
        If rs.RecordCount > 0 Then
            rs.MoveFirst
            Do While Not rs.EOF
                .AddItem rs!cveUsoCFDI & "     " & rs!UsoCFDI
                '.ItemData(.NewIndex) = rs!cveUsoCFDI
                rs.MoveNext
            Loop
            .Text = ""
        End If
    End With
End Sub

Private Sub LlenaFormaPago()
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset

    Dim i

    rs.Open "select * from Formaspago order by FormaPag", de.cn, adOpenKeyset, adLockReadOnly

    With cboFormaPago
        .Clear
        If rs.RecordCount > 0 Then
            rs.MoveFirst
            Do While Not rs.EOF
                .AddItem rs!cveFormaPag & "     " & rs!FormaPag
                '.ItemData(.NewIndex) = rs!cveFormaPag
                rs.MoveNext
            Loop
            .Text = ""
        End If
    End With
End Sub

Private Sub LlenaMetodoPago()
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset

    Dim i

    rs.Open "select * from metodopago order by MetodoPag", de.cn, adOpenKeyset, adLockReadOnly

    With cboMetodoPago
        .Clear
        If rs.RecordCount > 0 Then
            rs.MoveFirst
            Do While Not rs.EOF
                .AddItem rs!cveMetodoPag & "    " & rs!MetodoPag
                '.ItemData(.NewIndex) = rs!cveMetodoPag
                rs.MoveNext
            Loop
            .Text = ""
        End If
    End With
End Sub

Private Sub LlenaGrid()
    If Trim(txtCliente) = "" Then Exit Sub
    
    Dim r As Integer
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    sprDet.MaxRows = 0
    
    rs.Open "select cveRazonSocial, RazonSocial from RazonesSociales w where cliente = " & Val(txtCliente) & " order by RazonSocial", de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        rs.MoveFirst
        r = 1
        With sprDet
            .MaxRows = rs.RecordCount
            Do While Not rs.EOF
                .Row = r
                .Col = 1: .Text = rs!CveRazonSocial
                .Col = 2: .Text = rs!RazonSocial
                
                r = r + 1
                rs.MoveNext
            Loop
        End With
    End If
    
    limpiaObjetos
End Sub

Private Sub MuestraDatos()
    If Trim(txtCliente) = "" Then Exit Sub
    If Trim(txtClave) = "" Then Exit Sub
    
    Dim i As Integer
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset

    rs.Open "select R.rEGIMENfISCALrECEPTOR,r.Cliente, cte.cliente, r.cveRazonSocial, r.RazonSocial, r.RFC, r.Calle, r.Exterior, r.Interior, r.Colonia, r.Localidad, r.CP, cd.cveCiudad, cd.Ciudad, e.cveEstado, e.Estado, p.cvePais, p.Pais, r.CtaBancaria, r.Transporte, r.Telefono, r.Contacto, r.CorreoElectronico, mp.cveMetodoPag, mp.MetodoPag, fp.cveFormaPag, fp.FormaPag, up.cveUsoCFDI, up.UsoCFDI, r.ctacontable, r.Baja " & _
        "from RazonesSociales r " & _
        "inner join CLIENTES cte on r.Cliente = cte.cveCliente " & _
        "inner join Ciudades cd on r.Ciudad = cd.cveCiudad " & _
        "inner join Estados e on cd.Estado = e.cveEstado " & _
        "inner join Paises p on e.Pais = p.cvePais " & _
        "inner join metodopago mp on r.metodopago = mp.cveMetodoPag " & _
        "inner join formaspago fp on r.formapago = fp.cveFormaPag " & _
        "inner join usocfdi up on r.usocfdi = up.cveUsoCFDI " & _
        "Where r.Cliente = " & Val(txtCliente) & " And r.cveRazonSocial = " & Val(txtClave), de.cn, adOpenKeyset, adLockReadOnly

    If rs.RecordCount > 0 Then
        txtRazonSocial = rs!RazonSocial
        txtRfc = rs!rfc
        txtCalle = rs!calle
        txtNumExt = rs!exterior
        txtNumInt = rs!Interior
        txtLocalidad = rs!Localidad
        txtColonia = rs!colonia
        txtPais = rs!cvepais
        lblPais = rs!pais
        txtEstado = rs!cveestado
        lblEstado = rs!estado
        txtCiudad = rs!cveciudad
        lblCiudad = rs!ciudad
        txtCP = rs!CP
        txtCtaBancaria = rs!ctabancaria
        txtCtaContable = rs!ctacontable
        
        cboMetodoPago.Text = rs!cveMetodoPag & "     " & rs!MetodoPag
        cboFormaPago.Text = rs!cveFormaPag & "     " & rs!FormaPag
        cboUsoCFDI.Text = rs!cveUsoCFDI & "     " & rs!UsoCFDI
        If IsNull(rs!regimenfiscalreceptor) Then txtRegimen = "" Else txtRegimen = rs!regimenfiscalreceptor
        
'        With cboMetodoPago
'            For i = 0 To .ListCount - 1
'                If .ItemData(i) = rs!metodopago Then
'                   .ListIndex = i
'                   Exit For
'                End If
'            Next i
'        End With
        
        chkBaja.Value = rs!baja
        
        txtTransporte = rs!transporte
        txtTelefono = rs!telefono
        txtContacto = rs!contacto
        txtCorreo = rs!correoelectronico
        
        lblIndica = "EDITAR"
    Else
        MsgBox "No existen datos con los parámetros indicados", vbCritical, "Mensaje"
    End If
End Sub

Private Sub RefrescaNavega()
    If rsNavega.State = 1 Then rsNavega.Close

    rsNavega.Open "select cveRazonSocial from razonessociales where cliente = " & Val(txtCliente), de.cn, adOpenKeyset, adLockReadOnly
End Sub

'Private Sub LlenaMetodoPago()
'    Dim rs As adodb.Recordset
'    Set rs = New adodb.Recordset
'
'    Dim i
'
'    rs.Open "select * from metodopago", De.cn, adOpenKeyset, adLockReadOnly
'    cboMetodoPago.Clear
'
'    With cboMetodoPago
'        If rs.RecordCount > 0 Then
'            rs.MoveFirst
'            Do While Not rs.EOF
'                .AddItem rs!MetodoPag
'                .ItemData(.NewIndex) = rs!Clave
'                rs.MoveNext
'            Loop
'            cboMetodoPago.ListIndex = 0
'        End If
'    End With
'End Sub

Private Sub limpiaObjetos()
    txtRegimen = ""
    txtRazonSocial = ""
    txtRfc = ""
    txtCalle = ""
    txtColonia = ""
    txtNumExt = ""
    txtNumInt = ""
    txtLocalidad = ""
    txtPais = ""
    txtEstado = ""
    txtCiudad = ""
    txtCP = ""
    txtCtaBancaria = ""
    txtTransporte = ""
    txtTelefono = ""
    txtContacto = ""
    txtCorreo = ""

    LlenaMetodoPago
    LlenaFormaPago
    LlenaUsoCFDI
    txtCtaContable = ""
    chkBaja.Value = 0
    
    lblIndica = "NUEVO"
End Sub

Private Sub btnAnterior_Click()
    On Error GoTo error
    With rsNavega
        If .State = 0 Then MsgBox "No hay datos para mostrar o no ha indicado el cliente", vbCritical, "Mensaje": Exit Sub

        If .RecordCount > 0 Then
            .MovePrevious

            If .BOF Then .MoveFirst

            txtClave = !CveRazonSocial
            MuestraDatos
        Else
            MsgBox "No hay registros para mostrar", vbExclamation, "Mensaje"
        End If
    End With
    Exit Sub

error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnEliminar_Click()
    On Error GoTo error
    If lblIndica <> "EDITAR" Then MsgBox "No está en modo de consulta. No se permite eliminar registros", vbCritical, "Mensaje": Exit Sub
    
    If Trim(txtCliente) = "" Then MsgBox "Indique el cliente", vbCritical, "Mensaje": Exit Sub
    If Trim(txtClave) = "" Then MsgBox "Indique la clave de la razón social", vbCritical, "Mensaje": Exit Sub
    
    ' validar cuando cuando se tenga ya la columna de la razòn social en encfacturas
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select * from encfacturas where cliente = " & Val(txtCliente) & " and razonsocial = " & Val(txtClave), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then MsgBox "Razón social ya cuenta con facturas. Eliminación no permitida", vbCritical, "Mensaje": Exit Sub
    rs.Close
    rs.Open "select * from encpedidos where cliente = " & Val(txtCliente) & " and razonsocial = " & Val(txtClave), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then MsgBox "Razón social ya cuenta con Pedidos. Eliminación no permitida", vbCritical, "Mensaje": Exit Sub
    rs.Close
    rs.Open "select * from cargosCli where cliente = " & Val(txtCliente) & " and razonsocial = " & Val(txtClave), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then MsgBox "Razón social ya cuenta con movimientos en cobranza. Eliminación no permitida", vbCritical, "Mensaje": Exit Sub
    rs.Close
    
    de.cn.Execute "delete razonessociales where cliente = " & Val(txtCliente) & " and cverazonsocial = " & Val(txtClave)
    LlenaGrid
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnGuardar_Click()
    On Error GoTo error

    Dim varTrans As Boolean
    varTrans = False

    If Trim(txtCliente) = "" Then MsgBox "Indique el cliente", vbCritical, "Mensaje": txtCliente.SetFocus: Exit Sub
    If Trim(txtRazonSocial) = "" Then MsgBox "Indique la razón social", vbCritical, "Mensaje": txtRazonSocial.SetFocus: Exit Sub
    'If Trim(txtRfc) = "" Then MsgBox "Indique el RFC", vbCritical, "Mensaje": txtRfc.SetFocus: Exit Sub
    If Trim(txtCalle) = "" Then MsgBox "Indique la calle", vbCritical, "Mensaje": txtCalle.SetFocus: Exit Sub
    If Trim(txtNumExt) = "" Then MsgBox "Indique el número exterior", vbCritical, "Mensaje": txtNumExt.SetFocus: Exit Sub
    If Trim(txtColonia) = "" Then MsgBox "Indique la colonia", vbCritical, "Mensaje": txtColonia.SetFocus: Exit Sub
    If Trim(txtPais) = "" Then MsgBox "Indique el país", vbCritical, "Mensaje": txtPais.SetFocus: Exit Sub
    If Trim(txtEstado) = "" Then MsgBox "Indique el estado", vbCritical, "Mensaje": txtEstado.SetFocus: Exit Sub
    If Trim(txtCiudad) = "" Then MsgBox "Indique la ciudad", vbCritical, "Mensaje": txtCiudad.SetFocus: Exit Sub
    If Trim(txtCP) = "" Then MsgBox "Indique el cp", vbCritical, "Mensaje": txtCP.SetFocus: Exit Sub
    'If Trim(cboMetodoPago.Text) = "" Then MsgBox "Indique el método de pago", vbCritical, "Mensaje": cboMetodoPago.SetFocus: Exit Sub
    
    If Trim(cboUsoCFDI) = "" Then MsgBox "Indique el uso de CFDI", vbCritical, "Mensaje": cboUsoCFDI.SetFocus: Exit Sub
    If Trim(cboMetodoPago) = "" Then MsgBox "Indique el de metodo de pago", vbCritical, "Mensaje": cboMetodoPago.SetFocus: Exit Sub
    If Trim(cboFormaPago) = "" Then MsgBox "Indique la forma de pago", vbCritical, "Mensaje": cboFormaPago.SetFocus: Exit Sub
    If Trim(txtRegimen) = "" Then MsgBox "Indique el Regimen Fiscal del cliente", vbCritical, "Mensaje": txtRegimen.SetFocus: Exit Sub
    
    Dim rs As ADODB.Recordset
    Dim varEnUso As String
    
    Set rs = New ADODB.Recordset
    
    If lblIndica = "NUEVO" Then
        de.cn.BeginTrans
        varTrans = True
        
        ' valido que no se permita guardar dos veces la misma decripción de la razón social
        rs.Open "select * from razonessociales where cliente = " & Val(txtCliente) & " and  razonsocial = '" & Trim(txtRazonSocial) & "'", de.cn, adOpenKeyset, adLockReadOnly
        If rs.RecordCount > 0 Then MsgBox "Ya existe una razón social con la misma descripción. Proceso cancelado", vbCritical, "Mensaje": de.cn.RollbackTrans: txtRazonSocial.SetFocus: Exit Sub
        rs.Close
        
        rs.Open "select isnull(max(cverazonsocial), 0) + 1 as ClaveNueva from razonessociales", de.cn, adOpenKeyset, adLockReadOnly

        de.cn.Execute "insert razonessociales values(" & rs!clavenueva & ", " & Val(txtCliente) & ", '" & Trim(txtRazonSocial) & "', '" & Trim(txtRfc) & "', '" & Trim(txtCalle) & "', '" & Trim(txtNumExt) & "', '" & Trim(txtNumInt) & "', '" & Trim(txtColonia) & "', '" & Trim(txtLocalidad) & "', '" & Trim(txtCP) & "', " & Val(txtCiudad) & ", '" & Trim(txtCtaBancaria) & "',  '" & Trim(txtTransporte) & "', '" & Trim(txtTelefono) & "', '" & Trim(txtContacto) & "', '" & Trim(txtCorreo) & "', '" & Trim(Left(cboMetodoPago.Text, 5)) & "', '" & Trim(Left(cboFormaPago.Text, 5)) & "', '" & Trim(Left(cboUsoCFDI.Text, 5)) & "', '" & Trim(txtCtaContable) & "', 0, '" & varUsuario & "', '" & FechaYHoraServidor & "', '', '20010101','" & Trim(txtRegimen) & "')"
        de.cn.CommitTrans
        varTrans = False
        MsgBox "Registro generado correctamente", vbInformation, "Mensaje"
        
        LlenaGrid
    Else
        de.cn.BeginTrans
        varTrans = True
        
        ' valido que no se repita la razón social
        rs.Open "select * from razonessociales where cverazonsocial <> " & Val(txtClave) & " and  razonsocial = '" & Trim(txtRazonSocial) & "'", de.cn, adOpenKeyset, adLockReadOnly
        If rs.RecordCount > 0 Then MsgBox "Ya existe una descripción de la razón social con la calve  :  " & rs!CveRazonSocial & ".  Proceso cancelado.", vbCritical, "Mensaje": txtRazonSocial.SetFocus: de.cn.RollbackTrans: Exit Sub
        rs.Close
        
        varEnUso = "NO"
        ' valido si la razón social ya está en uso
        rs.Open "select * from encfacturas where cliente = " & Val(txtCliente) & " and razonsocial = " & Val(txtClave), de.cn, adOpenKeyset, adLockReadOnly
        If rs.RecordCount > 0 Then varEnUso = "FACTURAS"
        rs.Close
        rs.Open "Select * from CARGOSCLI where cliente = " & Val(txtCliente) & " and razonsocial = " & Val(txtClave), de.cn, adOpenKeyset, adLockReadOnly
        If rs.RecordCount > 0 Then varEnUso = "COBRANZA"
        rs.Close
        rs.Open "select * from encpedidos where cliente = " & Val(txtCliente) & " and razonsocial = " & Val(txtRazonSocial), de.cn, adOpenKeyset, adLockReadOnly
        If rs.RecordCount > 0 Then varEnUso = "PEDIDOS"
        rs.Close
        
        If varEnUso <> "NO" Then
            MsgBox "Razón social actualmente en uso en " & varEnUso & ". No se modificarán todos los datos", vbExclamation, "Mensje"
            de.cn.Execute "update razonessociales set regimenfiscalreceptor = '" & txtRegimen & "', razonsocial = '" & Trim(txtRazonSocial) & "', rfc = '" & Trim(txtRfc) & "', calle = '" & Trim(txtCalle) & "', exterior = '" & Trim(txtNumExt) & "', interior = '" & Trim(txtNumInt) & "', localidad = '" & Trim(txtLocalidad) & "', ciudad = " & Val(txtCiudad) & ", cp = '" & Trim(txtCP) & "', metodopago = '" & Trim(Left(cboMetodoPago.Text, 5)) & "', transporte = '" & Trim(txtTransporte) & "', telefono = '" & Trim(txtTelefono) & "', contacto = '" & Trim(txtContacto) & "', correoelectronico = '" & Trim(txtCorreo) & "' where cliente = " & Val(txtCliente) & " and cverazonsocial = " & Val(txtClave) & ""
        Else
            de.cn.Execute "update razonessociales set regimenfiscalreceptor = '" & txtRegimen & "', razonsocial = '" & Trim(txtRazonSocial) & "', rfc = '" & Trim(txtRfc) & "', calle = '" & Trim(txtCalle) & "', exterior = '" & Trim(txtNumExt) & "', interior = '" & Trim(txtNumInt) & "', colonia = '" & Trim(txtColonia) & "', localidad = '" & Trim(txtLocalidad) & "', ciudad = " & Val(txtCiudad) & ", cp = '" & Trim(txtCP) & "', ctabancaria = '" & Trim(txtCtaBancaria) & "', transporte = '" & Trim(txtTransporte) & "', telefono = '" & Trim(txtTelefono) & "', contacto = '" & Trim(txtContacto) & "', correoelectronico = '" & Trim(txtCorreo) & "', metodopago = '" & Trim(Left(cboMetodoPago.Text, 5)) & "', formapago = '" & Trim(Left(cboFormaPago.Text, 5)) & "', usocfdi = '" & Trim(Left(cboUsoCFDI.Text, 5)) & "', ctacontable = '" & Trim(txtCtaContable) & "', baja = " & chkBaja.Value & " where cverazonsocial = " & Val(txtClave)
        End If
        
         de.cn.Execute "UPDATE Documentos SET  dbo.Documentos.Nombre='" & Trim(txtRazonSocial) & "', dbo.Documentos.RFC='" & Trim(txtRfc) & "', " & _
        "dbo.Documentos.CP='" & Trim(txtCP) & "', " & _
        "dbo.Documentos.RegimenFiscalReceptor='" & Trim(txtRegimen) & "' FROM dbo.Documentos INNER JOIN " & _
        "dbo.EncFacturas ON dbo.Documentos.Folio = dbo.EncFacturas.NumFactura AND dbo.EncFacturas.Tipo = 'A' AND dbo.Documentos.TIPOSerie = 'FACTURA' " & _
        "Where (dbo.Documentos.EstatusFel = 0) And (dbo.Documentos.IdCliente = " & txtCliente & ") And (dbo.EncFacturas.RazonSocial = " & txtClave & ") "

        
        de.cn.CommitTrans
        varTrans = False
        
        MsgBox "Registro modificado con éxito", vbInformation, "Mensaje"
    End If
    
    rsNavega.Requery
    LlenaGrid
    btnNuevo_Click
    
    Exit Sub

error:
    If varTrans Then de.cn.RollbackTrans
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnImprimir_Click()
    On Error GoTo error
    With arRazonesSociales
        .AdoDatos.ConnectionString = de.cn.ConnectionString
        .AdoDatos.Source = "select c.cvecliente, c.cliente, rs.cverazonsocial, rs.razonsocial, rs.baja " & _
            "from Clientes c " & _
            "inner join razonessociales rs on c.cvecliente = rs.cliente " & _
            "order by c.cliente, rs.razonsocial "
            
        .PageSettings.LeftMargin = 800
        .PageSettings.RightMargin = 0
        .PageSettings.TopMargin = 700
        .PageSettings.BottomMargin = 300
        
        .lblFechaImp = FechaYHoraNormalServidor
        
        .Show
    End With
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Public Sub btnNuevo_Click()
    On Error GoTo error
    If Trim(txtCliente) = "" Then MsgBox "Indique el cliente", vbCritical, "Mensaje": txtCliente.SetFocus: Exit Sub
    limpiaObjetos
    txtClave = ""
    lblIndica = "NUEVO"
    txtRazonSocial.SetFocus
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnPrimero_Click()
    On Error GoTo error

    With rsNavega
        If .State = 0 Then MsgBox "No hay datos para mostrar o no ha indicado el cliente", vbCritical, "Mensaje": Exit Sub

        If .RecordCount > 0 Then
            .MoveFirst
            txtClave = !CveRazonSocial
            MuestraDatos
        Else
            MsgBox "No hay registros para mostrar", vbExclamation, "Mensaje"
        End If
    End With
    Exit Sub

error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnSalir_Click()
    Unload Me
End Sub

Private Sub btnSiguiente_Click()
    On Error GoTo error
    With rsNavega
        If .State = 0 Then MsgBox "No hay datos para mostrar o no ha indicado el cliente", vbCritical, "Mensaje": Exit Sub

        If .RecordCount > 0 Then
            .MoveNext

            If .EOF Then .MoveLast

            txtClave = !CveRazonSocial
            MuestraDatos
        Else
            MsgBox "No hay registros para mostrar", vbExclamation, "Mensaje"
        End If
    End With
    Exit Sub

error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnUltimo_Click()
    On Error GoTo error

    With rsNavega
        If .State = 0 Then MsgBox "No hay datos para mostrar o no ha indicado el cliente", vbCritical, "Mensaje": Exit Sub

        If .RecordCount > 0 Then
            .MoveLast
            txtClave = !CveRazonSocial
            MuestraDatos
        Else
            MsgBox "No hay registros para mostrar", vbExclamation, "Mensaje"
        End If
    End With
    Exit Sub

error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub cboFormaPago_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then cboUsoCFDI.SetFocus: Exit Sub
    KeyAscii = 0
End Sub

Private Sub cboMetodoPago_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then cboFormaPago.SetFocus: Exit Sub
    KeyAscii = 0
End Sub

Private Sub cboUsoCFDI_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtTransporte.SetFocus: Exit Sub
    KeyAscii = 0
End Sub

Private Sub Form_Load()
    On Error GoTo error
    'LlenaMetodoPago

    Set rsNavega = New ADODB.Recordset
    LlenaMetodoPago
    LlenaFormaPago
    LlenaUsoCFDI
    Exit Sub

error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub Form_Resize()
    'sprDet.Width = Me.Width - 8500
End Sub

Private Sub Form_Unload(Cancel As Integer)
Unload frmClientes

End Sub

Private Sub sprDet_DblClick(ByVal Col As Long, ByVal Row As Long)
    On Error GoTo error
    With sprDet
        .Row = Row
        .Col = 1
        
        txtClave = Val(.Text)
        txtClave_Validate True
    End With
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtCalle_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtNumExt.SetFocus: Exit Sub
End Sub

Private Sub txtCiudad_Change()
    lblCiudad = ""
End Sub

Private Sub txtCiudad_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If KeyAscii = 13 Then
        If Trim(txtCiudad) = "" Then
            varAyudaCatalogo = "Ciudades"
            varAyudaFiltro = Val(txtEstado)
            frmAyudaCatalogos.Show 1
            txtCiudad = varcveAyuda
        End If
        txtCiudad_Validate True
        If Trim(txtCiudad) <> "" Then txtCP.SetFocus
        Exit Sub
    End If

    ValidaSoloEntero KeyAscii
    Exit Sub

error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtCiudad_Validate(Cancel As Boolean)
    On Error GoTo error

    If Trim(txtCiudad) = "" Then Exit Sub
    If Trim(txtEstado) = "" Then MsgBox "Indique el estado", vbCritical, "Mensaje": txtCiudad = "": txtPais.SetFocus: Exit Sub

    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset

    rs.Open "select * from ciudades where cveciudad = " & Val(txtCiudad) & " and estado = " & Val(txtEstado), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtCiudad = rs!cveciudad
        lblCiudad = rs!ciudad
    Else
        txtCiudad = ""
        MsgBox "No existe ciudad con esta clave o no pertenece al estado seleccionado", vbCritical, "Mensaje"
    End If
    Exit Sub

error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtClave_Change()
    On Error GoTo error
    limpiaObjetos
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtClave_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If KeyAscii = 13 Then
        If Trim(txtClave) <> "" Then
            If rsNavega.RecordCount > 0 Then
                rsNavega.MoveFirst
                rsNavega.Find "cverazonsocial = " & Val(txtClave)
            End If

            txtClave_Validate True
            txtRazonSocial.SetFocus
        End If
        Exit Sub
    End If

    ValidaSoloEntero KeyAscii
    Exit Sub

error:
    MsgBox Err.Description, vbCritical, "Mensaje"
End Sub

Private Sub txtClave_Validate(Cancel As Boolean)
    On Error GoTo error
    If Trim(txtClave) = "" Then Exit Sub
    MuestraDatos
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtCliente_Change()
    On Error GoTo error
    txtClave = ""
    lblCliente = ""
    limpiaObjetos
    sprDet.MaxRows = 0
    If rsNavega.State = 1 Then rsNavega.Close
    lblIndica = "NUEVO"
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtCliente_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If KeyAscii = 13 Then
        If Trim(txtCliente) = "" Then
            varAyudaCatalogo = "Clientes"
            frmAyudaCatalogos.Show 1
            txtCliente = varcveAyuda
        End If
        txtCliente_Validate True
        'txtRazonSocial.SetFocus
        Exit Sub
    End If

    ValidaSoloEntero KeyAscii
    Exit Sub

error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Public Sub txtCliente_Validate(Cancel As Boolean)
    On Error GoTo error
    'If Trim(txtCliente) = "" Then Exit Sub

    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset

    rs.Open "select * from clientes where cveCliente = " & Val(txtCliente), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        lblCliente = rs!cliente
        RefrescaNavega
        LlenaGrid
        txtRazonSocial.SetFocus
    Else
        MsgBox "No existe cliente con la clave indicada", vbCritical, "Mensaje"
        txtCliente = ""
    End If
    Exit Sub

error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtColonia_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtLocalidad.SetFocus: Exit Sub
End Sub

Private Sub txtContacto_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtCorreo.SetFocus: Exit Sub
End Sub

Private Sub txtCorreo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then btnGuardar.SetFocus: Exit Sub
End Sub

Private Sub txtCP_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtCtaBancaria.SetFocus: Exit Sub
End Sub

Private Sub txtctaBancaria_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtCtaContable.SetFocus: Exit Sub
End Sub

Private Sub txtCtaContable_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then cboMetodoPago.SetFocus: Exit Sub
End Sub

Private Sub txtEstado_Change()
    lblEstado = ""
    txtCiudad = ""
End Sub

Private Sub txtEstado_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If KeyAscii = 13 Then
        If Trim(txtEstado) = "" Then
            varAyudaCatalogo = "Estados"
            varAyudaFiltro = Val(txtPais)
            frmAyudaCatalogos.Show 1
            txtEstado = varcveAyuda
        End If
        txtEstado_Validate True
        If Trim(txtEstado) <> "" Then txtCiudad.SetFocus
        Exit Sub
    End If

    ValidaSoloEntero KeyAscii
    Exit Sub

error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtEstado_Validate(Cancel As Boolean)
    On Error GoTo error

    If Trim(txtEstado) = "" Then Exit Sub
    If Trim(txtPais) = "" Then MsgBox "Indique el pais", vbCritical, "Mensaje": txtPais.SetFocus: Exit Sub

    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset

    rs.Open "select * from estados where cveestado = " & Val(txtEstado) & " and pais = " & Val(txtPais), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtEstado = rs!cveestado
        lblEstado = rs!estado
    Else
        txtEstado = ""
        MsgBox "No existe estado con esta clave o no pertenece al pais seleccionado", vbCritical, "Mensaje"
    End If
    Exit Sub

error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtLocalidad_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtPais.SetFocus: Exit Sub
End Sub

Private Sub txtNumExt_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtNumInt.SetFocus: Exit Sub
End Sub

Private Sub txtNumInt_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtColonia.SetFocus: Exit Sub
End Sub

Private Sub txtPais_Change()
    lblPais = ""
    txtEstado = ""
End Sub

Private Sub txtPais_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If KeyAscii = 13 Then
        If Trim(txtPais) = "" Then
            varAyudaCatalogo = "Paises"
            frmAyudaCatalogos.Show 1
            txtPais = varcveAyuda
        End If
        txtPais_Validate True
        If Trim(txtPais) <> "" Then txtEstado.SetFocus
        Exit Sub
    End If
    ValidaSoloEntero KeyAscii
    Exit Sub

error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtPais_Validate(Cancel As Boolean)
    On Error GoTo error
    If Trim(txtPais) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select * from paises where cvepais = " & Val(txtPais), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        lblPais = rs!pais
        txtEstado.SetFocus
    Else
        MsgBox "No existe pais con la clave indicada", vbCritical, "Mensaje": Exit Sub
        txtPais = ""
    End If
    Exit Sub

error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtRazonSocial_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtRfc.SetFocus: Exit Sub
End Sub

Private Sub txtRegimen_KeyPress(KeyAscii As Integer)
On Error GoTo error
    If KeyAscii = 13 Then
        If Trim(txtRegimen) = "" Then
            varAyudaCatalogo = "Regimen"
            frmAyudaCatalogos.Show 1
            txtRegimen = varcveAyuda
        End If
        'txtRegimen_Validate True
        'txtIVA.SetFocus
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtRFC_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtCalle.SetFocus: Exit Sub
End Sub

Private Sub txtTelefono_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtContacto.SetFocus: Exit Sub
End Sub

Private Sub txtTransporte_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtTelefono.SetFocus: Exit Sub
End Sub
