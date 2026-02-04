VERSION 5.00
Begin VB.Form frmAcceso 
   BackColor       =   &H00BF6624&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Acceso                                                                                                                     AVANCES"
   ClientHeight    =   4155
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   9540
   FillStyle       =   2  'Horizontal Line
   Icon            =   "frmAcceso.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4155
   ScaleWidth      =   9540
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      BackColor       =   &H00FFFFFF&
      Height          =   4515
      Left            =   0
      TabIndex        =   6
      Top             =   0
      Width           =   3315
      Begin VB.Image Image1 
         Height          =   4320
         Left            =   225
         Picture         =   "frmAcceso.frx":628A
         Top             =   675
         Width           =   2880
      End
      Begin VB.Image Image5 
         Height          =   600
         Left            =   75
         Picture         =   "frmAcceso.frx":9863
         Top             =   75
         Width           =   1920
      End
   End
   Begin VB.CommandButton cmdAceptar 
      BackColor       =   &H00FFFFFF&
      CausesValidation=   0   'False
      DownPicture     =   "frmAcceso.frx":A7EE
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   870
      Left            =   5100
      Picture         =   "frmAcceso.frx":B63E
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   2700
      Width           =   2970
   End
   Begin VB.TextBox txtContraseña 
      Alignment       =   2  'Center
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   720
      IMEMode         =   3  'DISABLE
      Left            =   4950
      MaxLength       =   15
      PasswordChar    =   "*"
      TabIndex        =   4
      Tag             =   "1"
      Top             =   1875
      Width           =   3915
   End
   Begin VB.TextBox txtUsuario 
      Alignment       =   2  'Center
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   720
      Left            =   4950
      MaxLength       =   15
      TabIndex        =   3
      Tag             =   "0"
      Top             =   1125
      Width           =   3915
   End
   Begin VB.TextBox txtEmp 
      Alignment       =   2  'Center
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   14.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   720
      Left            =   4950
      MaxLength       =   3
      TabIndex        =   2
      ToolTipText     =   "Clave Empresa"
      Top             =   375
      Width           =   3915
   End
   Begin VB.Image Image2 
      Height          =   720
      Left            =   4125
      Picture         =   "frmAcceso.frx":C6E7
      ToolTipText     =   "Empresa"
      Top             =   375
      Width           =   720
   End
   Begin VB.Image Image3 
      Height          =   720
      Left            =   4125
      Picture         =   "frmAcceso.frx":CD17
      ToolTipText     =   "Usuario"
      Top             =   1125
      Width           =   720
   End
   Begin VB.Image Image4 
      Height          =   720
      Left            =   4125
      Picture         =   "frmAcceso.frx":D357
      ToolTipText     =   "Contraseña"
      Top             =   1875
      Width           =   720
   End
   Begin VB.Label lblSistema 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      ForeColor       =   &H8000000E&
      Height          =   390
      Left            =   300
      TabIndex        =   1
      Top             =   2025
      Width           =   2940
   End
   Begin VB.Label lblEmpresa 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      ForeColor       =   &H8000000E&
      Height          =   390
      Left            =   4125
      TabIndex        =   0
      Top             =   2025
      Width           =   3165
   End
End
Attribute VB_Name = "frmAcceso"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim rs As ADODB.Recordset
Dim rsmesactual As ADODB.Recordset

Private Sub cmdAceptar_Click()
    On Error Resume Next 'GoTo Error
    Dim SesionesAbiertas, SesionesPermitidas
    Dim rsbusdf As ADODB.Recordset
    Dim cnLicencia As ADODB.Connection
    Set cnLicencia = New ADODB.Connection
    'local
      cnLicencia.ConnectionString = "Provider=SQLOLEDB.1;Password=sis1042;Persist Security Info=True;User ID=sa;Initial Catalog=Licencias;Data Source=LAPTOP-NG9VGP2C\SQLEXPRESS"
       CnNube = "Provider=SQLOLEDB.1;Password=sis1042;Persist Security Info=True;User ID=sa;Initial Catalog=Licencias;Data Source=LAPTOP-NG9VGP2C\SQLEXPRESS"
   
  
 'Backuplt
 'cnLicencia.ConnectionString = "Provider=MSOLEDBSQL;Server=backupserver.lt;Database=Licencias;UID=sa;PWD=Monjaraz24*;"
 'CnNube = "Provider=MSOLEDBSQL;Server=backupserver.lt;Database=Licencias;UID=sa;PWD=Monjaraz24*;"
  'CnNube = "Provider=SQLOLEDB.1;Password=Monjaraz24*;Persist Security Info=True;User ID=sa;Initial Catalog=Licencias;Data Source=backupserver.lt"

    'IONOS
   'cnLicencia.ConnectionString = "Provider=MSOLEDBSQL;Server=74.208.63.69,50180;Database=Licencias;UID=sa;PWD=Sa180570*;"
   'CnNube = "Provider=SQLOLEDB.1;Password=Sa180570*;Persist Security Info=True;User ID=sa;Initial Catalog=Licencias;Data Source=74.208.63.69,50180"

    'Provider=MSDataShape.1;Extended Properties="Server=mssql-115702-0.cloudclusters.net,10027;Database=EmpresaDemo;UID=Infoserv;PWD=Sa170366930";Persist Security Info=True; Data Provider=MSOLEDBSQL;
    cnLicencia.Open
    If cnLicencia.State <> 1 Then
        MsgBox "Conexion al modulo de licencias incorrecta. URGENTE LLAMAR A SISTEMAS!!! . Se intentara acceso Alternativo (IONOS)", vbCritical, "Error"
         'mi maquina
            'cnLicencia.ConnectionString = "Provider=SQLOLEDB.1;Password=sis1042;Persist Security Info=True;User ID=sa;Initial Catalog=Licencias;Data Source=DESKTOP-4FC7PVV"
            'CnNube = "Provider=SQLOLEDB.1;Password=sis1042;Persist Security Info=True;User ID=sa;Initial Catalog=Licencias;Data Source=DESKTOP-4FC7PVV"
   
        'controlcalzado
            cnLicencia.ConnectionString = "Provider=MSOLEDBSQL;Server=cCalzado.com;Database=Licencias;UID=sa;PWD=Monjaraz24*;"
            CnNube = "Provider=MSOLEDBSQL;Server=cCalzado.com;Database=Licencias;UID=sa;PWD=Monjaraz24*;"
            'CnNube = "Provider=SQLOLEDB.1;Password=Monjaraz24*;Persist Security Info=True;User ID=sa;Initial Catalog=Licencias;Data Source=ccalzado.com"
        cnLicencia.Open
        If cnLicencia.State <> 1 Then
            MsgBox "Conexion al modulo de licencias incorrecta. LLame a su proveedor de sistemas. SIN ACCESO AL SEGUNDO MODULO DE LICENCIAS (HOSTINGER)", vbCritical, "Error"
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
    
    If rsbusdf!Estatus = 0 Then
        MsgBox "LA LICENCIA DE USO DE SU SISTEMA ESTA SUSPENDIDA. LLAME A SU PROVEEDOR DE SISTEMAS", vbCritical, "SEGURIDAD"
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
        
        Con.Open
        If Con.State <> 1 Then
            MsgBox "No se pudo conectar a sus Datos. LLame a su proveedor de sistemas", vbCritical, "Error"
            cnLicencia.Close
            End
        End If
        'MsgBox " a ver hata aqui"
         'DE.cn.ConnectionString = ""
         
         
         'DE.cn.ConnectionString = rsbusdf!cadenaconexion
          'DE.cn.ConnectionString = Con.ConnectionString
          DE.cn = Con
          'DE.cn.ConnectionString = ""
          'MsgBox DE.cn.ConnectionString
        DE.cn.ConnectionTimeout = 0
        DE.cn.Open
        DE.cn.Open
        Con.Close
    
        rsbusdf.Close
        
        DE.cn.Execute "set dateformat dmy delete sesionesabiertas where entrada < DATEADD(week, -1, getdate())"
   
        Dim rs As ADODB.Recordset
        Set rs = New ADODB.Recordset
    
        rs.Open "SELECT * FROM Usuarios WHERE usuario = '" & Trim(txtUsuario) & "' AND contraseña = '" & txtContraseña & "' and suspendido=0", DE.cn, adOpenKeyset, adLockReadOnly
        
        If rs.RecordCount > 0 Then
        If rs!regavan = 0 Then
            MsgBox "Usuario no puede capturar avances", vbInformation, "Uuarios"
            End
        End If
        'aqui debo hacer lo del aumento de la conexion activa en licencias
            varUsuario = rs!cveusuario
            varNombreUsuario = rs!usuario
        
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
            DE.cn.Execute "insert into sesionesabiertas values('" & Sesion & "'," & varUsuario & ",'" & FechaYHoraServidor & "',NULL,'')"
            'AUMENTO LAS CONEXIONESACTIVAS
            cnLicencia.Execute "update estatuslicencias set conexionesactivas=CONEXIONESACTIVAS+1 where cvesistema=1 and cveempresa=" & varEmpresaNube & ""

        
            frmAvances.Show
            rs.Close
            
            Unload Me
             
            'Exit Sub
        Else
            MsgBox "No pudo Acceder al sistema, revise lo siguiente: 1. Que el Usuario y Contraseña sean correctos, o bien, 2. El Usuario no se encuentra suspendido", vbInformation, "ERROR"
            DE.cn.Close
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
