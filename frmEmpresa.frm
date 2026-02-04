VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form frmEmpresa 
   BackColor       =   &H00BF6624&
   Caption         =   "Daatos de la empresa"
   ClientHeight    =   7590
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   16155
   LinkTopic       =   "Form1"
   ScaleHeight     =   7590
   ScaleWidth      =   16155
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame4 
      BackColor       =   &H00BF6624&
      Caption         =   "Otras Configuraciones"
      ForeColor       =   &H00FFFFFF&
      Height          =   855
      Left            =   240
      TabIndex        =   57
      Top             =   6480
      Width           =   6135
      Begin VB.CheckBox chkSinAvances 
         BackColor       =   &H00BF6624&
         Caption         =   "Lotes sin Avances"
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   240
         TabIndex        =   58
         Top             =   240
         Width           =   2055
      End
   End
   Begin VB.Frame Frame3 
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
      Height          =   2415
      Left            =   6600
      TabIndex        =   33
      Top             =   1575
      Width           =   9240
      Begin VB.TextBox txtRFC 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   6150
         MaxLength       =   20
         TabIndex        =   61
         Top             =   750
         Width           =   2610
      End
      Begin VB.TextBox txtRegPatronal 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   6150
         MaxLength       =   20
         TabIndex        =   59
         Top             =   300
         Width           =   2610
      End
      Begin VB.TextBox txtRegimen 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1215
         MaxLength       =   5
         TabIndex        =   40
         Top             =   570
         Width           =   960
      End
      Begin VB.TextBox txtLugarExpedicion 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   2400
         MaxLength       =   6
         TabIndex        =   39
         Top             =   225
         Width           =   1110
      End
      Begin VB.TextBox txtIVA 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   735
         TabIndex        =   38
         Top             =   915
         Width           =   765
      End
      Begin VB.TextBox txtIVARet 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1170
         TabIndex        =   37
         Top             =   1260
         Width           =   840
      End
      Begin VB.TextBox txtInteresMoratorio 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1650
         TabIndex        =   36
         Top             =   1605
         Width           =   990
      End
      Begin VB.TextBox txtRutaInvoice 
         Height          =   315
         Left            =   2100
         TabIndex        =   35
         Top             =   1950
         Width           =   6435
      End
      Begin VB.CommandButton cmdFindRutaInvoice 
         Caption         =   "..."
         Height          =   285
         Left            =   8610
         TabIndex        =   34
         ToolTipText     =   "Buscar ruta de CFD..."
         Top             =   1950
         Width           =   450
      End
      Begin VB.Label Label24 
         BackStyle       =   0  'Transparent
         Caption         =   "RFC:"
         ForeColor       =   &H00FFFFFF&
         Height          =   225
         Left            =   4350
         TabIndex        =   62
         Top             =   810
         Width           =   735
      End
      Begin VB.Label Label23 
         BackStyle       =   0  'Transparent
         Caption         =   "Registro Patronal IMSS:"
         ForeColor       =   &H00FFFFFF&
         Height          =   225
         Left            =   4350
         TabIndex        =   60
         Top             =   360
         Width           =   1710
      End
      Begin VB.Label Label2 
         BackStyle       =   0  'Transparent
         Caption         =   "Régimen:"
         ForeColor       =   &H00FFFFFF&
         Height          =   225
         Left            =   225
         TabIndex        =   50
         Top             =   630
         Width           =   795
      End
      Begin VB.Label Label3 
         BackStyle       =   0  'Transparent
         Caption         =   "Lugar de expedición   (CP):"
         ForeColor       =   &H00FFFFFF&
         Height          =   225
         Left            =   225
         TabIndex        =   49
         Top             =   285
         Width           =   2100
      End
      Begin VB.Label Label4 
         BackStyle       =   0  'Transparent
         Caption         =   "IVA:"
         ForeColor       =   &H00FFFFFF&
         Height          =   225
         Left            =   225
         TabIndex        =   48
         Top             =   975
         Width           =   375
      End
      Begin VB.Label Label5 
         BackStyle       =   0  'Transparent
         Caption         =   "IVA retenido:"
         ForeColor       =   &H00FFFFFF&
         Height          =   225
         Left            =   225
         TabIndex        =   47
         Top             =   1320
         Width           =   1215
      End
      Begin VB.Label Label6 
         BackStyle       =   0  'Transparent
         Caption         =   "Interés moratorio:"
         ForeColor       =   &H00FFFFFF&
         Height          =   225
         Left            =   225
         TabIndex        =   46
         Top             =   1665
         Width           =   1515
      End
      Begin VB.Label Label7 
         BackStyle       =   0  'Transparent
         Caption         =   "Ruta destino de CFDIs:"
         ForeColor       =   &H00FFFFFF&
         Height          =   225
         Left            =   225
         TabIndex        =   45
         Top             =   2010
         Width           =   1740
      End
      Begin VB.Label lblRegimen 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   225
         Left            =   2250
         TabIndex        =   44
         Top             =   675
         Width           =   6000
      End
      Begin VB.Label Label8 
         BackStyle       =   0  'Transparent
         Caption         =   "%"
         ForeColor       =   &H00FFFFFF&
         Height          =   225
         Left            =   1575
         TabIndex        =   43
         Top             =   975
         Width           =   225
      End
      Begin VB.Label Label9 
         BackStyle       =   0  'Transparent
         Caption         =   "%"
         ForeColor       =   &H00FFFFFF&
         Height          =   225
         Left            =   2025
         TabIndex        =   42
         Top             =   1350
         Width           =   300
      End
      Begin VB.Label Label10 
         BackStyle       =   0  'Transparent
         Caption         =   "%"
         ForeColor       =   &H00FFFFFF&
         Height          =   225
         Left            =   2700
         TabIndex        =   41
         Top             =   1650
         Width           =   375
      End
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00BF6624&
      Caption         =   "Datos generales"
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
      Height          =   4740
      Left            =   225
      TabIndex        =   10
      Top             =   1575
      Width           =   6240
      Begin VB.TextBox txtEmail 
         Height          =   320
         Left            =   1515
         TabIndex        =   55
         Top             =   4200
         Width           =   4500
      End
      Begin VB.TextBox txtTelefonos 
         Height          =   320
         Left            =   915
         TabIndex        =   53
         Top             =   3825
         Width           =   5100
      End
      Begin VB.TextBox txtNombreComercial 
         Height          =   320
         Left            =   1515
         TabIndex        =   51
         Top             =   315
         Width           =   4500
      End
      Begin VB.TextBox txtCalle 
         Height          =   320
         Left            =   645
         TabIndex        =   21
         Top             =   690
         Width           =   5370
      End
      Begin VB.TextBox txtNumExt 
         Height          =   320
         Left            =   945
         TabIndex        =   20
         Top             =   1035
         Width           =   1785
      End
      Begin VB.TextBox txtNumInt 
         Height          =   320
         Left            =   945
         TabIndex        =   19
         Top             =   1380
         Width           =   1785
      End
      Begin VB.TextBox txtColonia 
         Height          =   320
         Left            =   945
         TabIndex        =   18
         Top             =   1725
         Width           =   5070
      End
      Begin VB.TextBox txtLocalidad 
         Height          =   320
         Left            =   945
         TabIndex        =   17
         Top             =   2115
         Width           =   5070
      End
      Begin VB.TextBox txtCiudad 
         Height          =   320
         Left            =   945
         TabIndex        =   16
         Top             =   3210
         Width           =   615
      End
      Begin VB.CommandButton btnBuscarCiudad 
         BackColor       =   &H00FFFFFF&
         Height          =   330
         Left            =   1665
         Picture         =   "frmEmpresa.frx":0000
         Style           =   1  'Graphical
         TabIndex        =   15
         Top             =   3225
         Width           =   495
      End
      Begin VB.TextBox txtPais 
         Height          =   320
         Left            =   960
         TabIndex        =   14
         Top             =   2520
         Width           =   615
      End
      Begin VB.CommandButton btnBuscaPais 
         BackColor       =   &H00FFFFFF&
         Height          =   330
         Left            =   1665
         Picture         =   "frmEmpresa.frx":02D0
         Style           =   1  'Graphical
         TabIndex        =   13
         Top             =   2520
         Width           =   495
      End
      Begin VB.TextBox txtEstado 
         Height          =   320
         Left            =   945
         TabIndex        =   12
         Top             =   2865
         Width           =   615
      End
      Begin VB.CommandButton btnBuscaEstado 
         BackColor       =   &H00FFFFFF&
         Height          =   330
         Left            =   1665
         Picture         =   "frmEmpresa.frx":05A0
         Style           =   1  'Graphical
         TabIndex        =   11
         Top             =   2865
         Width           =   495
      End
      Begin VB.Label Label22 
         BackStyle       =   0  'Transparent
         Caption         =   "Correo electrónico:"
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   150
         TabIndex        =   56
         Top             =   4215
         Width           =   1440
      End
      Begin VB.Label Label21 
         BackStyle       =   0  'Transparent
         Caption         =   "Teléfonos:"
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   150
         TabIndex        =   54
         Top             =   3840
         Width           =   765
      End
      Begin VB.Label Label20 
         BackStyle       =   0  'Transparent
         Caption         =   "Nombre comercial:"
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   150
         TabIndex        =   52
         Top             =   330
         Width           =   1365
      End
      Begin VB.Label lblCiudad 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H8000000E&
         Height          =   315
         Left            =   2250
         TabIndex        =   32
         Top             =   3210
         Width           =   3780
      End
      Begin VB.Label lblPais 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H8000000E&
         Height          =   255
         Left            =   2235
         TabIndex        =   31
         Top             =   2565
         Width           =   3870
      End
      Begin VB.Label lblEstado 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H8000000E&
         Height          =   255
         Left            =   2250
         TabIndex        =   30
         Top             =   2910
         Width           =   3795
      End
      Begin VB.Label Label19 
         BackStyle       =   0  'Transparent
         Caption         =   "Calle:"
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   150
         TabIndex        =   29
         Top             =   705
         Width           =   540
      End
      Begin VB.Label Label18 
         BackStyle       =   0  'Transparent
         Caption         =   "Num Ext:"
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   150
         TabIndex        =   28
         Top             =   1050
         Width           =   840
      End
      Begin VB.Label Label17 
         BackStyle       =   0  'Transparent
         Caption         =   "Num Int:"
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   150
         TabIndex        =   27
         Top             =   1395
         Width           =   765
      End
      Begin VB.Label Label14 
         BackStyle       =   0  'Transparent
         Caption         =   "Colonia:"
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   150
         TabIndex        =   26
         Top             =   1740
         Width           =   765
      End
      Begin VB.Label Label13 
         BackStyle       =   0  'Transparent
         Caption         =   "Localidad:"
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   150
         TabIndex        =   25
         Top             =   2130
         Width           =   990
      End
      Begin VB.Label Label12 
         BackStyle       =   0  'Transparent
         Caption         =   "Ciudad:"
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   150
         TabIndex        =   24
         Top             =   3240
         Width           =   690
      End
      Begin VB.Label Label15 
         BackStyle       =   0  'Transparent
         Caption         =   "Pais:"
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   150
         TabIndex        =   23
         Top             =   2505
         Width           =   675
      End
      Begin VB.Label Label16 
         BackStyle       =   0  'Transparent
         Caption         =   "Estado:"
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   150
         TabIndex        =   22
         Top             =   2880
         Width           =   705
      End
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00BF6624&
      Caption         =   "Logo de la empresa"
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
      Height          =   3015
      Left            =   6600
      TabIndex        =   7
      Top             =   4125
      Width           =   7590
      Begin VB.CommandButton btnFoto 
         BackColor       =   &H00FFFFFF&
         Height          =   540
         Left            =   6750
         Picture         =   "frmEmpresa.frx":0870
         Style           =   1  'Graphical
         TabIndex        =   9
         Top             =   300
         Width           =   555
      End
      Begin VB.TextBox txtLogoEmpresa 
         Height          =   315
         Left            =   180
         TabIndex        =   8
         Top             =   375
         Width           =   6510
      End
      Begin VB.Image imgLogoEmpresa 
         BorderStyle     =   1  'Fixed Single
         Height          =   1995
         Left            =   150
         Stretch         =   -1  'True
         Top             =   825
         Width           =   3705
      End
   End
   Begin VB.CommandButton btnSalir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Salir"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   750
      Picture         =   "frmEmpresa.frx":113A
      Style           =   1  'Graphical
      TabIndex        =   6
      Top             =   0
      Width           =   735
   End
   Begin VB.TextBox txtFotoProductos 
      Height          =   315
      Left            =   12480
      TabIndex        =   4
      Top             =   75
      Visible         =   0   'False
      Width           =   2160
   End
   Begin VB.CommandButton btnRutaProductos 
      Caption         =   "..."
      Height          =   285
      Left            =   14700
      TabIndex        =   3
      ToolTipText     =   "Buscar ruta de CFD..."
      Top             =   75
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.TextBox txtNombre 
      Height          =   315
      Left            =   960
      TabIndex        =   0
      Top             =   1080
      Width           =   7515
   End
   Begin VB.CommandButton btnGuardar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "&Guardar"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   0
      Picture         =   "frmEmpresa.frx":1655
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   0
      Width           =   735
   End
   Begin MSComDlg.CommonDialog CommonDialog 
      Left            =   1950
      Top             =   0
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.Label Label11 
      BackStyle       =   0  'Transparent
      Caption         =   "Ruta de imagenes de productos:"
      ForeColor       =   &H00FFFFFF&
      Height          =   225
      Left            =   10050
      TabIndex        =   5
      Top             =   135
      Visible         =   0   'False
      Width           =   2640
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Nombre:"
      ForeColor       =   &H00FFFFFF&
      Height          =   225
      Left            =   150
      TabIndex        =   2
      Top             =   1140
      Width           =   795
   End
End
Attribute VB_Name = "frmEmpresa"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub llenaDatos()
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select e.*, c.cveciudad, c.ciudad, edo.cveestado, edo.estado, p.cvepais, p.pais " & _
        "from empresa e " & _
        "inner join ciudades c on e.ciudad = c.cveciudad " & _
        "inner join estados edo on c.estado = edo.cveestado " & _
        "inner join paises p on edo.pais = p.cvepais ", de.cn, adOpenKeyset, adLockReadOnly
        
    If rs.RecordCount > 0 Then
        txtNombre = rs!Nombre
        txtNombreComercial = rs!NombreComercial
        txtCalle = rs!calle
        txtNumExt = rs!numext
        txtNumInt = rs!numint
        txtColonia = rs!Colonia
        txtLocalidad = rs!Localidad
        txtPais = rs!cvepais
        lblPais = rs!pais
        txtEstado = rs!cveestado
        lblEstado = rs!estado
        txtCiudad = rs!cveciudad
        lblCiudad = rs!ciudad
        
        If IsNull(rs!LogoEmpresa) Then txtLogoEmpresa = "" Else txtLogoEmpresa = rs!LogoEmpresa
        
        txtTelefonos = rs!telefono
        txtEMail = rs!email
        txtLugarExpedicion = rs!LugarExpedicion
        txtRegimen = rs!regimen
        txtIVA = rs!iva
        txtIVARet = rs!ivaretenido
        txtInteresMoratorio = rs!interesmoratorio
        txtRutaInvoice = rs!rutainvoice
        'txtFotoProductos = rs!fotoproductos
        'If IsNull(rs!fotoproductos) Then txtLogoEmpresa = "" Else txtLogoEmpresa = rs!fotoproductos
        
        'txtLogoEmpresa = rs!logoempresa
        txtTelefonos = rs!telefono
        txtEMail = rs!email
        If IsNull(rs!sinavances) Then chkSinAvances.Value = 0 Else chkSinAvances.Value = rs!sinavances
        If IsNull(rs!registroPatronal) Then txtRegPatronal = "" Else txtRegPatronal = rs!registroPatronal
        If IsNull(rs!rfc) Then txtRfc = "" Else txtRfc = rs!rfc
    End If
End Sub

Private Sub btnBuscarCiudad_Click()
    On Error GoTo error
    
    If Trim(txtEstado) = "" Then MsgBox "Indique el estado.", vbCritical, "Mensaje": txtEstado.SetFocus: Exit Sub
    
    varAyudaCatalogo = "Ciudades"
    varAyudaFiltro = Val(txtEstado)
    frmAyudaCatalogos.Show 1 ' EL 1 ES PARA INDICAR QUE SE ABRA EN MODO MODAL PARA CUANDO SE CIERRE CONTINÚE EJECUTANDO LAS INSTRUCCIÓN SIGUIENTE EN ESTE CÓDIGO
    txtCiudad = varcveAyuda
    lblCiudad = varDescAyuda
    Exit Sub
    
error:
    MsgBox Err.Description
End Sub

Private Sub btnFoto_Click()
    On Error Resume Next
    CommonDialog.ShowOpen
    If CommonDialog.FileName <> Empty Then txtLogoEmpresa = CommonDialog.FileName
End Sub

Private Sub btnGuardar_Click()
    On Error GoTo error
    
    ' valido usuario
    varProceso = "Modifica Empresa"
    
    varAutorizado = ""
    frmContraseña.Show 1
    If varAutorizado <> "AUTORIZADO" Then
        MsgBox "Usuario no autorizado para este procecso", vbCritical, "Mensaje"
        Exit Sub
    End If
    varAutorizado = ""
    varUsuarioCancela = 0
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select * from empresa", de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        de.cn.Execute "update empresa set nombre = '" & Trim(txtNombre) & "', nombrecomercial = '" & Trim(txtNombreComercial) & "', calle = '" & Trim(txtCalle) & "', numext = '" & Trim(txtNumExt) & "', numint = '" & Trim(txtNumInt) & "', colonia = '" & Trim(txtColonia) & "', localidad = '" & Trim(txtLocalidad) & "', ciudad = " & Val(txtCiudad) & ", lugarexpedicion =  '" & Trim(txtLugarExpedicion) & "', regimen = '" & Trim(txtRegimen) & "', iva = " & Val(Format(txtIVA, "#0.00")) & ", ivaretenido = " & Val(Format(txtIVARet, "#0.00")) & ", interesmoratorio = " & Val(Format(txtInteresMoratorio, "#0.00")) & ", rutainvoice = '" & Trim(txtRutaInvoice) & "', fotoproductos = '" & Trim(txtFotoProductos) & "', telefono = '" & Trim(txtTelefonos) & "', logoempresa = '" & Trim(txtLogoEmpresa) & "', email = '" & Trim(txtEMail) & "', usuariocancela = '" & varUsuarioCancela & "', fecCancela = '" & FechaYHoraServidor & "',sinavances='" & chkSinAvances.Value & "',RegistroPatronal= '" & txtRegPatronal & "'" & _
",Rfc= '" & txtRfc & "'"
    Else
        de.cn.Execute "insert empresa values('" & Trim(txtNombre) & "', '" & Trim(txtNombreComercial) & "', '" & Trim(txtCalle) & "', '" & Trim(txtNumExt) & "', '" & Trim(txtNumInt) & "', '" & Trim(txtColonia) & "', '" & Trim(txtLocalidad) & "', " & Val(txtCiudad) & ", '" & Trim(txtLugarExpedicion) & "', '" & Trim(txtRegimen) & "', " & Val(Format(txtIVA, "#0.00")) & ", " & Val(Format(txtIVARet, "#0.00")) & ", " & Val(Format(txtInteresMoratorio, "#0.00")) & ", '" & Trim(txtRutaInvoice) & "', '" & Trim(txtFotoProductos) & "', '" & Trim(txtLogoEmpresa) & "', '" & Trim(txtTelefonos) & "', '" & Trim(txtEMail) & "', '" & varUsuario & "', '" & FechaYHoraServidor & "', '', '20010101','" & chkSinAvances.Value & "','" & txtRegPatronal & "','" & txtRfc & "' )"
    End If
    
    MsgBox "Registro almacenado con éxito", vbInformation, "Mensaje"
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnRutaProductos_Click()
    Dim lpIDList As Long
    Dim sBuffer As String
    Dim szTitle As String
    Dim tBrowseInfo As BrowseInfo

    szTitle = "Seleccione la ruta donde se almacenan los CFD"
    With tBrowseInfo
        .hwndOwner = Me.hwnd
        .lpszTitle = lstrcat(szTitle, "")
        .ulFlags = BIF_RETURNONLYFSDIRS + BIF_DONTGOBELOWDOMAIN
    End With
    lpIDList = SHBrowseForFolder(tBrowseInfo)
    If (lpIDList) Then
        sBuffer = Space(MAX_PATH)
        SHGetPathFromIDList lpIDList, sBuffer
        sBuffer = Left(sBuffer, InStr(sBuffer, vbNullChar) - 1)
        txtFotoProductos.Text = UCase(sBuffer) & "\"
    End If
End Sub

Private Sub btnSalir_Click()
    Unload Me
End Sub

Private Sub cmdFindRutaInvoice_Click()
    Dim lpIDList As Long
    Dim sBuffer As String
    Dim szTitle As String
    Dim tBrowseInfo As BrowseInfo

    szTitle = "Seleccione la ruta donde se almacenan los CFD"
    With tBrowseInfo
        .hwndOwner = Me.hwnd
        .lpszTitle = lstrcat(szTitle, "")
        .ulFlags = BIF_RETURNONLYFSDIRS + BIF_DONTGOBELOWDOMAIN
    End With
    lpIDList = SHBrowseForFolder(tBrowseInfo)
    If (lpIDList) Then
        sBuffer = Space(MAX_PATH)
        SHGetPathFromIDList lpIDList, sBuffer
        sBuffer = Left(sBuffer, InStr(sBuffer, vbNullChar) - 1)
        txtRutaInvoice.Text = UCase(sBuffer) & "\"
    End If
End Sub


Private Sub Form_Load()
    On Error GoTo error
    llenaDatos

    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtCalle_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtNumExt.SetFocus
End Sub

Private Sub txtCiudad_Change()
    lblCiudad = ""
End Sub

Private Sub txtCiudad_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    
    If KeyAscii = 13 Then
        If Trim(txtCiudad) = "" Then
            If Trim(txtEstado) <> "" Then
                varAyudaCatalogo = "Ciudades"
                varcveAyuda = ""
                varAyudaFiltro = Val(txtEstado)
                frmAyudaCatalogos.Show 1
                txtCiudad = varcveAyuda
            End If
        End If
        
        txtCiudad_Validate True
        If Trim(txtCiudad) <> "" Then txtTelefonos.SetFocus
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
    If Trim(txtEstado) = "" Then txtCiudad = "": MsgBox "Indique el estado", vbCritical, "Mensaje": txtPais.SetFocus: Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select * from ciudades where cveciudad = " & Val(txtCiudad) & " and estado = " & Val(txtEstado), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtCiudad = rs!cveciudad
        lblCiudad = rs!ciudad
        txtLugarExpedicion.SetFocus
    Else
        txtCiudad = ""
        MsgBox "No existe ciudad con esta clave o no pertenece al estado seleccionado", vbCritical, "Mensaje"
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub


Private Sub txtColonia_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtLocalidad.SetFocus
End Sub

Private Sub txtEMail_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtLugarExpedicion.SetFocus
End Sub

Private Sub txtEstado_Change()
    lblEstado = ""
    txtCiudad = ""
End Sub

Private Sub txtEstado_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    
    If KeyAscii = 13 Then
        If Trim(txtEstado) = "" Then
            If Trim(txtPais) <> "" Then
                varAyudaCatalogo = "Estados"
                varcveAyuda = ""
                varAyudaFiltro = Val(txtPais)
                frmAyudaCatalogos.Show 1
                txtEstado = varcveAyuda
            End If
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
    If Trim(txtPais) = "" Then txtEstado = "": MsgBox "Indique el pais", vbCritical, "Mensaje": txtPais.SetFocus: Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select * from estados where cveestado = " & Val(txtEstado) & " and pais = " & Val(txtPais), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtEstado = rs!cveestado
        lblEstado = rs!estado
        txtCiudad.SetFocus
    Else
        txtEstado = ""
        MsgBox "No existe estado con esta clave o no pertenece al pais seleccionado", vbCritical, "Mensaje"
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
    
End Sub

Private Sub btnBuscaEstado_Click()
    On Error GoTo error
    
    If Trim(txtPais) = "" Then MsgBox "Indique el país.", vbCritical, "Mensaje": txtPais.SetFocus: Exit Sub
    
    varAyudaFiltro = ""
    
    varAyudaCatalogo = "Estados"
    varAyudaFiltro = Val(txtPais)
    varcveAyuda = ""
    frmAyudaCatalogos.Show 1 ' EL 1 ES PARA INDICAR QUE SE ABRA EN MODO MODAL PARA CUANDO SE CIERRE CONTINÚE EJECUTANDO LAS INSTRUCCIÓN SIGUIENTE EN ESTE CÓDIGO
    txtEstado = varcveAyuda
    txtEstado_Validate True
    Exit Sub
    
error:
    MsgBox Err.Description
End Sub


Private Sub txtInteresMoratorio_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtRutaInvoice.SetFocus
End Sub

Private Sub txtIva_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtIVARet.SetFocus
End Sub

Private Sub txtIVARet_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtInteresMoratorio.SetFocus
End Sub

Private Sub txtLocalidad_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtPais.SetFocus
End Sub

Private Sub txtLogoEmpresa_Change()
    On Error GoTo error
    
    imgLogoEmpresa.Picture = LoadPicture(Trim(txtLogoEmpresa))
    
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtLogoEmpresa_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtLugarExpedicion.SetFocus
End Sub

Private Sub txtLugarExpedicion_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(txtLugarExpedicion) <> "" Then
            'txtLugarExpedicion_Validate True
        End If
        txtRegimen.SetFocus
        Exit Sub
    End If
    
    ValidaSoloEntero KeyAscii
End Sub

Private Sub txtLugarExpedicion_Validate(Cancel As Boolean)
'    If Trim(txtLugarExpedicion) = "" Then Exit Sub
'
'    Dim rs As ADODB.Recordset
'    Set rs = New ADODB.Recordset
'
'    rs.Open "select * from codigospostales where codigopostal = " & Val(txtLugarExpedicion), de.cn, adOpenKeyset, adLockReadOnly
'    If rs.RecordCount <= 0 Then
'        MsgBox "Código no existe en la lista autorizada por el SAT", vbCritical, "Mensaje"
'        txtLugarExpedicion = ""
'    End If
End Sub

Private Sub txtNombre_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtNombreComercial.SetFocus
End Sub

Private Sub txtNombreComercial_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtCalle.SetFocus
End Sub

Private Sub txtNumExt_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtNumInt.SetFocus
End Sub

Private Sub txtNumInt_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtColonia.SetFocus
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
            varcveAyuda = ""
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
    
    rs.Open "select cvePais as clave, pais as descripcion from paises where cvepais = " & Val(txtPais), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtPais = rs!Clave
        lblPais = rs!Descripcion
        btnGuardar.SetFocus
    Else
        MsgBox "No existe pais con esta clave", vbCritical, "Mensaje"
        txtPais = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnBuscaPais_Click()
    On Error GoTo error

    varAyudaCatalogo = "Paises"
    varcveAyuda = ""
    frmAyudaCatalogos.Show 1 ' EL 1 ES PARA INDICAR QUE SE ABRA EN MODO MODAL PARA CUANDO SE CIERRE CONTINÚE EJECUTANDO LAS INSTRUCCIÓN SIGUIENTE EN ESTE CÓDIGO
    txtPais = varcveAyuda
    txtPais_Validate True
    Exit Sub
    
error:
    MsgBox Err.Description
End Sub


Private Sub txtRegimen_Change()
    lblRegimen = ""
End Sub

Private Sub txtRegimen_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If KeyAscii = 13 Then
        If Trim(txtRegimen) = "" Then
            varAyudaCatalogo = "Regimen"
            frmAyudaCatalogos.Show 1
            txtRegimen = varcveAyuda
        End If
        txtRegimen_Validate True
        txtIVA.SetFocus
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtRegimen_Validate(Cancel As Boolean)
    On Error GoTo error
    If Trim(txtRegimen) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select * from regimenfiscales where claveregimen = '" & Trim(txtRegimen) & "'", de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        lblRegimen = rs!nombreregimen
    Else
        MsgBox "No existe regimen con la clave indicada", vbCritical, "Mensaje"
        txtRegimen = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtRutaInvoice_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then cmdFindRutaInvoice.SetFocus
End Sub

Private Sub txtTelefonos_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtEMail.SetFocus
End Sub
