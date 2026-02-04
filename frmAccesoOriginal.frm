VERSION 5.00
Begin VB.Form frmAccesooriginal 
   BackColor       =   &H00BF6624&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Acceso"
   ClientHeight    =   2550
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   7440
   FillStyle       =   2  'Horizontal Line
   Icon            =   "frmAccesoOriginal.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2550
   ScaleWidth      =   7440
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox txtEmp 
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   2700
      MaxLength       =   3
      TabIndex        =   0
      Top             =   375
      Width           =   840
   End
   Begin VB.CommandButton Command1 
      BackColor       =   &H8000000D&
      CausesValidation=   0   'False
      DownPicture     =   "frmAccesoOriginal.frx":628A
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   900
      Left            =   7275
      Picture         =   "frmAccesoOriginal.frx":70DA
      Style           =   1  'Graphical
      TabIndex        =   6
      Top             =   4500
      Width           =   930
   End
   Begin VB.TextBox txtUsuario 
      Height          =   300
      Left            =   4350
      MaxLength       =   15
      TabIndex        =   1
      Tag             =   "0"
      Top             =   375
      Width           =   1605
   End
   Begin VB.TextBox txtContraseña 
      Height          =   300
      IMEMode         =   3  'DISABLE
      Left            =   4350
      MaxLength       =   15
      PasswordChar    =   "*"
      TabIndex        =   2
      Tag             =   "1"
      Top             =   825
      Width           =   1605
   End
   Begin VB.CommandButton cmdAceptar 
      BackColor       =   &H00FFFFFF&
      CausesValidation=   0   'False
      DownPicture     =   "frmAccesoOriginal.frx":79F1
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   500
      Left            =   4650
      Picture         =   "frmAccesoOriginal.frx":8841
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   1275
      Width           =   945
   End
   Begin VB.Label lblAgentes 
      BackStyle       =   0  'Transparent
      Caption         =   "&Empresa:"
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
      Height          =   300
      Index           =   2
      Left            =   1875
      TabIndex        =   9
      Top             =   450
      Width           =   795
   End
   Begin VB.Label lblSistema 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      ForeColor       =   &H8000000E&
      Height          =   390
      Left            =   300
      TabIndex        =   8
      Top             =   2025
      Width           =   2940
   End
   Begin VB.Label lblEmpresa 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      ForeColor       =   &H8000000E&
      Height          =   390
      Left            =   4125
      TabIndex        =   7
      Top             =   2025
      Width           =   3165
   End
   Begin VB.Image Image8 
      Appearance      =   0  'Flat
      Height          =   1215
      Left            =   3675
      Picture         =   "frmAccesoOriginal.frx":9BC7
      Stretch         =   -1  'True
      Top             =   4575
      Width           =   1140
   End
   Begin VB.Image Image7 
      Appearance      =   0  'Flat
      Height          =   1185
      Left            =   1800
      Picture         =   "frmAccesoOriginal.frx":AB11
      Top             =   4200
      Visible         =   0   'False
      Width           =   945
   End
   Begin VB.Image Image6 
      Appearance      =   0  'Flat
      Height          =   1425
      Left            =   225
      Picture         =   "frmAccesoOriginal.frx":B472
      Stretch         =   -1  'True
      Top             =   150
      Width           =   1350
   End
   Begin VB.Image Image5 
      Appearance      =   0  'Flat
      Height          =   1125
      Left            =   225
      Picture         =   "frmAccesoOriginal.frx":C343
      Stretch         =   -1  'True
      Top             =   3975
      Visible         =   0   'False
      Width           =   1050
   End
   Begin VB.Image Image4 
      Appearance      =   0  'Flat
      Height          =   975
      Left            =   5475
      Picture         =   "frmAccesoOriginal.frx":D111
      Stretch         =   -1  'True
      Top             =   3600
      Visible         =   0   'False
      Width           =   1035
   End
   Begin VB.Image Image3 
      Appearance      =   0  'Flat
      Height          =   1350
      Left            =   2100
      Picture         =   "frmAccesoOriginal.frx":E23E
      Top             =   2925
      Visible         =   0   'False
      Width           =   1350
   End
   Begin VB.Image Image2 
      Appearance      =   0  'Flat
      Height          =   975
      Left            =   300
      Picture         =   "frmAccesoOriginal.frx":F172
      Stretch         =   -1  'True
      Top             =   3075
      Visible         =   0   'False
      Width           =   1110
   End
   Begin VB.Image Image1 
      Appearance      =   0  'Flat
      Height          =   855
      Left            =   4575
      Picture         =   "frmAccesoOriginal.frx":FE1B
      Top             =   2925
      Visible         =   0   'False
      Width           =   885
   End
   Begin VB.Label lblAgentes 
      BackStyle       =   0  'Transparent
      Caption         =   "&Usuario:"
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
      Height          =   300
      Index           =   0
      Left            =   3600
      TabIndex        =   5
      Top             =   450
      Width           =   795
   End
   Begin VB.Label lblAgentes 
      BackStyle       =   0  'Transparent
      Caption         =   "Contraseña:"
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
      Height          =   225
      Index           =   1
      Left            =   3225
      TabIndex        =   4
      Top             =   870
      Width           =   1035
   End
End
Attribute VB_Name = "frmAccesooriginal"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim rs As ADODB.Recordset
Dim rsmesactual As ADODB.Recordset

Private Sub cmdAceptar_Click()
   On Error Resume Next
    Dim SesionesAbiertas, SesionesPermitidas
    Dim rsbusdf As ADODB.Recordset
    Dim cnLicencia As ADODB.Connection
    Set cnLicencia = New ADODB.Connection
    'mi maquina
cnLicencia.ConnectionString = "Provider=SQLOLEDB.1;Password=sis1042;Persist Security Info=True;User ID=sa;Initial Catalog=Licencias;Data Source=LAPTOP-NG9VGP2C\SQLEXPRESS"
CnNube = "Provider=SQLOLEDB.1;Password=sis1042;Persist Security Info=True;User ID=sa;Initial Catalog=Licencias;Data Source=LAPTOP-NG9VGP2C\SQLEXPRESS"
   
 'Backuplt
' cnLicencia.ConnectionString = "Provider=MSOLEDBSQL;Server=backupserver.lt;Database=Licencias;UID=sa;PWD=Monjaraz24*;"
' CnNube = "Provider=MSOLEDBSQL;Server=backupserver.lt;Database=Licencias;UID=sa;PWD=Monjaraz24*;" '"Provider=SQLOLEDB.1;Password=Monjaraz24*;Persist Security Info=True;User ID=sa;Initial Catalog=Licencias;Data Source=backupserver.lt"




'cnLicencia.ConnectionString = "Provider=MSOLEDBSQL;Server=82.112.250.16;Database=Licencias;UID=sa;PWD=Monjaraz24*;"
'  CnNube = "Provider=MSOLEDBSQL;Server=82.112.250.16;Database=Licencias;UID=sa;PWD=Monjaraz24*;" '"Provider=SQLOLEDB.1;Password=Monjaraz24*;Persist Security Info=True;User ID=sa;Initial Catalog=Licencias;Data Source=backupserver.lt"

   
   'IONOS
'cnLicencia.ConnectionString = "Provider=MSOLEDBSQL;Server=74.208.63.69,50180;Database=Licencias;UID=sa;PWD=Sa180570*;"
'CnNube = "Provider=SQLOLEDB.1;Password=Sa180570*;Persist Security Info=True;User ID=sa;Initial Catalog=Licencias;Data Source=74.208.63.69,50180"
    
    'cloud clusters
  '  cnLicencia.ConnectionString = "Provider=MSOLEDBSQL;Server=mssql-115702-0.cloudclusters.net,10027;Database=Licencias;UID=Infoserv;PWD=Sa180570*;"
   ' CnNube = "Provider=MSOLEDBSQL;Server=mssql-115702-0.cloudclusters.net,10027;Database=Licencias;UID=Infoserv;PWD=Sa180570*;"
    'Provider=MSDataShape.1;Extended Properties="Server=mssql-115702-0.cloudclusters.net,10027;Database=EmpresaDemo;UID=Infoserv;PWD=Sa170366930";Persist Security Info=True; Data Provider=MSOLEDBSQL;
    cnLicencia.Open
    If cnLicencia.State <> 1 Then
        MsgBox "Conexion al modulo de licencias incorrecta. REVISE SU CONEXION A INTERNET!!! . Se intentara acceso Alternativo (BKH)", vbCritical, "Error"
         'mi maquina
            'cnLicencia.ConnectionString = "Provider=SQLOLEDB.1;Password=sis1042;Persist Security Info=True;User ID=sa;Initial Catalog=Licencias;Data Source=DESKTOP-4FC7PVV"
            'CnNube = "Provider=SQLOLEDB.1;Password=sis1042;Persist Security Info=True;User ID=sa;Initial Catalog=Licencias;Data Source=DESKTOP-4FC7PVV"
   
        'controlcalzado ahora ccalzado
            cnLicencia.ConnectionString = "Provider=MSOLEDBSQL;Server=ccalzado.com;Database=Licencias;UID=sa;PWD=Monjaraz24*;"
            CnNube = "Provider=MSOLEDBSQL;Server=ccalzado.com;Database=Licencias;UID=sa;PWD=Monjaraz24*;"  '"Provider=SQLOLEDB.1;Password=Monjaraz24*;Persist Security Info=True;User ID=sa;Initial Catalog=Licencias;Data Source=ccalzado.com"
        cnLicencia.Open
        If cnLicencia.State <> 1 Then
            MsgBox "Conexion al modulo de licencias incorrecta. LLame a su proveedor de INTERNET. SIN ACCESO AL SEGUNDO MODULO DE LICENCIAS (CCH)", vbCritical, "Error"
            End
        End If
    End If
    
    
    
     Set rsbusdf = New ADODB.Recordset
        ' busco la empresa con la clave corta
        rsbusdf.Open "select * from vwestatuslicencia where cvecorta= '" & UCase(txtEmp) & "' and cvesistema=1 ", cnLicencia, adOpenKeyset, adLockReadOnly
    
    If rsbusdf.RecordCount = 0 Then
        MsgBox "Empresa no valida. Vuelva a intentarlo", vbCritical, "Error"
        rsbusdf.Close
        cnLicencia.Close
        End
    End If
        
    SesionesAbiertas = rsbusdf!conexionesactivas + 1
    SesionesPermitidas = rsbusdf!conexiones
    VarVersion = "01 JUNIO 2025 21:00"
    If rsbusdf!Estatus = 0 Then
        MsgBox "LA LICENCIA DE USO DE SU SISTEMA ESTA SUSPENDIDA. LLAME A SU PROVEEDOR DE SISTEMAS", vbCritical, "SEGURIDAD"
        rsbusdf.Close
        cnLicencia.Close
        End
    End If
    If rsbusdf!fechaversion <> VarVersion Then
        MsgBox "LA VERSION DE SU SISTEMA NO ES LA ACTUAL " & VarVersion & ". LLAME A SU PROVEEDOR DE SISTEMAS", vbCritical, "SEGURIDAD"
        rsbusdf.Close
        cnLicencia.Close
        End
    End If
    lblEmpresa = rsbusdf!RazonSocial
    VarRSNube = rsbusdf!RazonSocial
    varEmpresaNube = rsbusdf!cveempresa
    'lblSistema = "1-" + strMAC
    If rsbusdf.RecordCount > 0 Then
        Dim Con As ADODB.Connection
        Set Con = New ADODB.Connection
        Con.ConnectionString = rsbusdf!cadenaconexion
        CnTransfer = rsbusdf!cadenaconexion
        
        Con.Open
        If Con.State <> 1 Then
            MsgBox "No se pudo conectar a sus Datos. REVISE SU CONEXION DE RED E INTERNET", vbCritical, "Error"
            cnLicencia.Close
            End
        End If
        'MsgBox " a ver hata aqui"
         
         'de.cn.ConnectionString = rsbusdf!cadenaconexion
        de.cn = Con
        de.cn.Open
        'de.cn.Open
        Con.Close
    
        rsbusdf.Close
        
        de.cn.Execute "set dateformat dmy delete sesionesabiertas where entrada < DATEADD(week, -1, getdate())"
   
        Dim rs As ADODB.Recordset
        Set rs = New ADODB.Recordset
    
        rs.Open "SELECT * FROM Usuarios WHERE usuario = '" & Trim(txtUsuario) & "' AND contraseña = '" & txtContraseña & "' and suspendido=0", de.cn, adOpenKeyset, adLockReadOnly
        
        If rs.RecordCount > 0 Then
        'aqui debo hacer lo del aumento de la conexion activa en licencias
            
            varUsuario = rs!cveusuario
            varUsInicial = rs!Usuario
        If SesionesAbiertas > SesionesPermitidas Then
        'aqui no le permito la entrada porque ya estan todas ocupadas
            frmSesiones.lblSesiones.Caption = "Esta intentando abrir una cantidad maxima de sesiones permitidas (" & SesionesPermitidas & ")"
            'en este formulario cierro las sesiones y debo inicializar conexionesactivas a 0
            frmSesiones.Show 1
            cnLicencia.Close
            End
            
        End If
        'inserto la sesion
            Sesion = FechaYHoraServidor
            de.cn.Execute "insert into sesionesabiertas values('" & Sesion & "'," & varUsuario & ",'" & FechaYHoraServidor & "',NULL,'')"
            'AUMENTO LAS CONEXIONESACTIVAS
            cnLicencia.Execute "update estatuslicencias set conexionesactivas=CONEXIONESACTIVAS+1 where cvesistema=1 and cveempresa=" & varEmpresaNube & ""
            
        
            mnuPrincipal.Show
            'varCancelaLote = rs!cancelalote
            If rs!ventas = 1 Then mnuPrincipal.btnVentas.Enabled = True Else mnuPrincipal.btnVentas.Enabled = False
            If rs!costos = 1 Then mnuPrincipal.btnCostos.Enabled = True Else mnuPrincipal.btnCostos.Enabled = False
            If rs!compras = 1 Then mnuPrincipal.btnCompras.Enabled = True Else mnuPrincipal.btnCompras.Enabled = False
            If rs!Produccion = 1 Then mnuPrincipal.btnProduccion.Enabled = True Else mnuPrincipal.btnProduccion.Enabled = False
            If rs!cobranza = 1 Then mnuPrincipal.btnCobranza.Enabled = True Else mnuPrincipal.btnCobranza.Enabled = False
            If rs!pagosprov = 1 Then mnuPrincipal.btnPagos.Enabled = True Else mnuPrincipal.btnPagos.Enabled = False
            If rs!Almacenpt = 1 Then mnuPrincipal.btnAlmacenPT.Enabled = True Else mnuPrincipal.btnAlmacenPT.Enabled = False
            If rs!nominas = 1 Then mnuPrincipal.btnNominas.Enabled = True Else mnuPrincipal.btnNominas.Enabled = False
            If rs!configuraciones = 1 Then mnuPrincipal.btnConfiguraciones.Enabled = True Else mnuPrincipal.btnConfiguraciones.Enabled = False
            If rs!Auxcompras = 1 Then mnuCompras.mnuaux.Enabled = True Else mnuCompras.mnuaux.Enabled = False
             If rs!Auxventas = 1 Then mnuVentas.mnuAuxClientes.Enabled = True Else mnuVentas.mnuAuxClientes.Enabled = False
             If rs!Antigcompras = 1 Then mnuCompras.mnuProv.Enabled = True Else mnuCompras.mnuProv.Enabled = False
             If rs!Antigventas = 1 Then mnuVentas.mnuAntg.Enabled = True Else mnuVentas.mnuAntg.Enabled = False
             If rs!ContraCompras = 1 Then mnuCompras.mnuContra.Enabled = True Else mnuCompras.mnuContra.Enabled = False
             If rs!listapreciosMaq = 1 Then PermListaPreciosMaq = 1 Else PermListaPreciosMaq = 0
             If rs!pagoMaquila = 1 Then permCierrePagoMaq = 1 Else permCierrePagoMaq = 0
             If rs!altaconceptosnomina = 1 Then permAltaConceptosNomina = 1 Else permAltaConceptosNomina = 0
             If rs!EMPLEADOS = 1 Then permEmpleados = 1 Else permEmpleados = 0
             If rs!explosionesoc = 1 Then permExplosionesOC = 1 Else permExplosionesOC = 0
             mnuPrincipal.Label1 = "Compilacion 7 Agosto 25"
            
            rs.Close
            
            Unload Me
             
            'Exit Sub
        Else
            MsgBox "No pudo Acceder al sistema, revise lo siguiente: 1. Que el Usuario y Contraseña sean correctos, o bien, 2. El Usuario no se encuentra suspendido", vbInformation, "ERROR"
            de.cn.Close
            txtUsuario.SetFocus
        End If
        
        
    End If
    cnLicencia.Close
    Exit Sub
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub Command2_Click()

End Sub

Private Sub Form_Load()
Sesion = Now
'On Error GoTo errores
' Dim strLinea As String
' Dim CS As String
' Dim ruta
' Dim existe
' Dim NumCon
' existe = ""
'
'Dim MAC As New Class1 ' si es un modulo de clase, sino, excluir
'Dim sRemoteMacAddress As String
'Winsock1.RemoteHost = Winsock1.LocalHostName
'Dim strNombre As String
'Dim strMAC As String
'strNombre = ""
'strMAC = ""
'
'strNombre = Winsock1.LocalHostName
'If Len(strNombre) > 0 Then
'    If MAC.GetRemoteMACAddress(Winsock1.LocalIP, sRemoteMacAddress, "-") Then
'        strMAC = sRemoteMacAddress
'    Else
'        MsgBox "(SendARP error en llamado). No se pudo obtener MAC de equipo"
'        End
'    End If
'End If
'
'    Dim cnLicencia As ADODB.Connection
'    Set cnLicencia = New ADODB.Connection
'    cnLicencia.ConnectionString = "Provider=SQLOLEDB.1;Password=sis1042;Persist Security Info=True;User ID=sa;Initial Catalog=Licencias;Data Source=DESKTOP-4FC7PVV"
'    'cnLicencia.ConnectionString = "Provider=MSOLEDBSQL;Server=mssql-124753-0.cloudclusters.net,17954;Database=Licencias;UID=Infoserv;PWD=Sa180570*;"
'    'Provider=MSDataShape.1;Extended Properties="Server=mssql-115702-0.cloudclusters.net,10027;Database=EmpresaDemo;UID=Infoserv;PWD=Sa170366930";Persist Security Info=True; Data Provider=MSOLEDBSQL;
'    cnLicencia.Open
'    If cnLicencia.State <> 1 Then
'        MsgBox "Conexion al modulo de licencias incorrecta. LLame a su proveedor de sistemas", vbCritical, "Error"
'        End
'    End If
'
'     Set rsbusdf = New ADODB.Recordset
'        ' voy a buscar la clave del sisema y la cve de la empresa y la mac en la licencia web
'        rsbusdf.Open "select * from vwmaclicencia where cvesistema=1   and direccion= '" & strMAC & "'", cnLicencia, adOpenKeyset, adLockReadOnly
'        If rsbusdf.RecordCount <= 0 Then
'             MsgBox "El equipo no tiene permitido el acceso a CONTROL CALZADO. LLAME A SU PROVEEDOR DE SISTEMAS", vbCritical, "SEGURIDAD"
'             rsbusdf.Close
'             cnLicencia.Close
'             End
'        Else
'        varEmpresaNube = 0
'          If rsbusdf.RecordCount > 1 Then
'            'TIENE QUE ELEGIR LA EMPRESA, CIERRA BUSDF Y LA ABRE CON LA EMPRESA ELEGIDA
'                rsbusdf.MoveFirst
'
'                frmSelEmpresa.sprEmpresas.MaxRows = 0
'                frmSelEmpresa.sprEmpresas.MaxRows = rsbusdf.RecordCount
'                Dim rx
'                For rx = 1 To rsbusdf.RecordCount
'                   frmSelEmpresa.sprEmpresas.Row = rx
'                   frmSelEmpresa.sprEmpresas.Col = 1
'                   frmSelEmpresa.sprEmpresas.Text = Str(rsbusdf!cveempresa)
'                   frmSelEmpresa.sprEmpresas.Col = 2
'                   frmSelEmpresa.sprEmpresas.Text = rsbusdf!RazonSocial
'                   rsbusdf.MoveNext
'
'                Next rx
'                 frmSelEmpresa.Show 1
'                If varEmpresaNube = 0 Then
'                    MsgBox "Error Empresa no Valida", vbCritical, "Error"
'                     End
'                Else
'                'ahora si abre la mac con la empresa indicada
'                Set rsbusdf = New ADODB.Recordset
'                ' voy a buscar la clave del sisema y la cve de la empresa y la mac en la licencia web
'                rsbusdf.Open "select * from vwmaclicencia where cveempresa= " & varEmpresaNube & " and cvesistema=1   and direccion= '" & strMAC & "'", cnLicencia, adOpenKeyset, adLockReadOnly
'
'                End If
'          Else
'                varEmpresaNube = rsbusdf!cveempresa
'
'
'
'          End If
'
'        If varEmpresaNube = 0 Then
'            MsgBox "Error Empresa no Valida", vbCritical, "Error"
'            End
'        End If
'
'        End If
'        If rsbusdf!Estatus = 0 Then
'            MsgBox "LA LICENCIA DE USO DE SU SISTEMA ESTA SUSPENDIDA. LLAME A SU PROVEEDOR DE SISTEMAS", vbCritical, "SEGURIDAD"
'            rsbusdf.Close
'            cnLicencia.Close
'            End
'        End If
'    lblEmpresa = rsbusdf!RazonSocial
'    VarRSNube = rsbusdf!RazonSocial
'    lblSistema = "1-" + strMAC
'    If rsbusdf.RecordCount > 0 Then
'        Dim Con As ADODB.Connection
'        Set Con = New ADODB.Connection
'        Con.ConnectionString = rsbusdf!cadenaconexion
'        Con.Open
'        If Con.State <> 1 Then
'            MsgBox "No se pudo conectar a sus Datos. LLame a su proveedor de sistemas", vbCritical, "Error"
'            End
'        End If
'        'MsgBox " a ver hata aqui"
'
'         de.cn.ConnectionString = rsbusdf!cadenaconexion
'        de.cn.Open
'        Con.Close
'
'        'de.cn.Attributes
'
'        'cnK1.Close
'    End If
'    rsbusdf.Close
'    cnLicencia.Close
'    Exit Sub
'errores:
'MsgBox Err.Description
'End

End Sub

Private Sub Form_Terminate()
    End
End Sub

Private Sub txtContraseña_GotFocus()
    SeleccionaTexto txtContraseña
End Sub

Private Sub txtContraseña_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then cmdAceptar.SetFocus
End Sub

Private Sub txtEmp_Change()
If Len(txtEmp) = 3 Then txtUsuario.SetFocus
End Sub

Private Sub txtUsuario_GotFocus()
    SeleccionaTexto txtUsuario
End Sub

Private Sub txtUsuario_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtContraseña.SetFocus
End Sub

Private Sub Winsock1_Error(ByVal Number As Integer, Description As String, ByVal Scode As Long, ByVal Source As String, ByVal HelpFile As String, ByVal HelpContext As Long, CancelDisplay As Boolean)

End Sub
