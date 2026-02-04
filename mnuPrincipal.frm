VERSION 5.00
Begin VB.Form mnuPrincipal 
   BackColor       =   &H00BF6624&
   Caption         =   "Control calzado      V.  Unificada CFDI 4.0 "
   ClientHeight    =   7710
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   12435
   LinkTopic       =   "Form1"
   ScaleHeight     =   7710
   ScaleWidth      =   12435
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton Command1 
      Caption         =   "..."
      Height          =   315
      Left            =   11925
      TabIndex        =   12
      ToolTipText     =   "Acerca de"
      Top             =   0
      Width           =   315
   End
   Begin VB.CommandButton btnConfiguraciones 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Configuraciones"
      Height          =   540
      Left            =   75
      Style           =   1  'Graphical
      TabIndex        =   10
      Top             =   6075
      Width           =   1515
   End
   Begin VB.CommandButton btnSalir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Cerrar Sesión"
      CausesValidation=   0   'False
      Height          =   810
      Left            =   75
      Picture         =   "mnuPrincipal.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   8
      Top             =   6675
      Width           =   1530
   End
   Begin VB.CommandButton btnNominas 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Nominas"
      Height          =   690
      Left            =   75
      Style           =   1  'Graphical
      TabIndex        =   7
      Top             =   5325
      Width           =   1515
   End
   Begin VB.CommandButton btnAlmacenPT 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Almacén PT"
      Height          =   690
      Left            =   75
      Style           =   1  'Graphical
      TabIndex        =   6
      Top             =   4575
      Width           =   1515
   End
   Begin VB.CommandButton btnPagos 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Pagos"
      Height          =   690
      Left            =   75
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   3825
      Width           =   1515
   End
   Begin VB.CommandButton btnCobranza 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Cobranza"
      Height          =   690
      Left            =   75
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   3075
      Width           =   1515
   End
   Begin VB.CommandButton btnCompras 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Compras"
      Height          =   690
      Left            =   75
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   1575
      Width           =   1515
   End
   Begin VB.CommandButton btnVentas 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Ventas"
      Height          =   690
      Left            =   75
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   825
      Width           =   1515
   End
   Begin VB.CommandButton btnProduccion 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Producción"
      Height          =   690
      Left            =   75
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   2325
      Width           =   1515
   End
   Begin VB.CommandButton btnCostos 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Costos"
      Height          =   690
      Left            =   75
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   75
      Width           =   1515
   End
   Begin VB.Label Label2 
      BackColor       =   &H00BF6624&
      Caption         =   "© Jose de Jesús Monjaraz Lopez.  Todos los derechos reservados"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00E0E0E0&
      Height          =   315
      Left            =   7350
      TabIndex        =   13
      Top             =   7425
      Width           =   4890
   End
   Begin VB.Label Label1 
      Alignment       =   1  'Right Justify
      BackStyle       =   0  'Transparent
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   6
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000E&
      Height          =   240
      Left            =   9825
      TabIndex        =   11
      Top             =   7350
      Width           =   2490
   End
   Begin VB.Label lblEmpresa 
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
      Height          =   465
      Left            =   3975
      TabIndex        =   9
      Top             =   0
      Width           =   7440
   End
   Begin VB.Image Image1 
      BorderStyle     =   1  'Fixed Single
      Height          =   6810
      Left            =   2025
      Picture         =   "mnuPrincipal.frx":051B
      Stretch         =   -1  'True
      Top             =   525
      Width           =   10275
   End
End
Attribute VB_Name = "mnuPrincipal"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub btnAlmacenPT_Click()
    mnuAlmacenPT.Show
End Sub

Private Sub btnCobranza_Click()
    mnuCobranza.Show
End Sub

Private Sub btnCompras_Click()
    mnuCompras.Show
End Sub

Private Sub btnConfiguraciones_Click()
mnuConfiguraciones.Show
End Sub

Private Sub btnCostos_Click()
    mnuCostos.Show
End Sub

Private Sub btnNominas_Click()
    mnuNominas.Show
End Sub

Private Sub btnPagos_Click()
    mnuPagos.Show
End Sub

Private Sub btnProduccion_Click()
    mnuProduccion.Show
End Sub

Private Sub btnSalir_Click()
Dim cnLicencia As ADODB.Connection
    Set cnLicencia = New ADODB.Connection
    cnLicencia.ConnectionString = CnNube
    'cnLicencia.ConnectionString = "Provider=MSOLEDBSQL;Server=mssql-124753-0.cloudclusters.net,17954;Database=Licencias;UID=Infoserv;PWD=Sa180570*;"
    
    cnLicencia.Open
  
cnLicencia.Execute "update estatuslicencias set conexionesactivas=CONEXIONESACTIVAS-1 where cvesistema=1 and cveempresa=" & varEmpresaNube & " and conexionesactivas>0"
de.cn.Execute "UPDATE SESIONESABIERTAS SET SALIDA='" & FechaYHoraServidor & "' WHERE SESION= '" & Sesion & "' AND USUARIO= " & varUsuario & ""

cnLicencia.Close
    End
End Sub

Private Sub btnVentas_Click()
    mnuVentas.Show
End Sub



Private Sub Command1_Click()
frmAcercade.Show 1
End Sub

Private Sub Form_Load()
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    'de.rscmSobres_Grouping.Open
    ' genera vendedor cero
    'selecciono la ruta de la empresa
    rs.Open "Select * from empresa", de.cn, adOpenKeyset, adLockPessimistic
    If rs.RecordCount > 0 Then
    LogoEmpresa = rs!LogoEmpresa
    NombreCorto = rs!NombreComercial
    End If
    
    rs.Close

    rs.Open "select * from vendedores where cvevendedor = 0", de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount <= 0 Then de.cn.Execute "insert vendedores values(0, '--', '', '20010101', '', '20010101')"
    rs.Close

    ' generdo pais cero
    rs.Open "select * from paises where cvepais = 0", de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount <= 0 Then de.cn.Execute "insert paises values(0, '--', '', '', '20010101', '', '20010101')"
    rs.Close
    
    ' generdo pais de MEXICO con clave 1. Esto para cumplir con el catálogo del SAT de paises
    rs.Open "select * from paises where cvepais = 1", de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        de.cn.Execute "update paises set pais = 'México' where cvepais = 1"
    Else
        de.cn.Execute "insert paises values(1, 'México', 'MEX', '', '20010101', '', '20010101')"
    End If
    rs.Close
    
    ' genero estado cero
    rs.Open "select * from estados where cveestado = 0", de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount <= 0 Then
        MsgBox "No se localizan registros en el catálogo de estados. Debe generar los estados conforme el catálogo del SAT.", vbExclamation, "Mensaje"
        de.cn.Execute "insert estados values(0, '--', 0, '', '20010101', '', '20010101')"
    End If
    rs.Close
    
    ' genero ciudad cero
    rs.Open "select * from ciudades where cveciudad = 0", de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount <= 0 Then de.cn.Execute "insert ciudades values(0, '--', 0, '', '20010101', '', '20010101')"
    rs.Close
    
    ' genera cliente general
    rs.Open "select * from clientes where cvecliente = 0", de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount <= 0 Then de.cn.Execute "insert clientes values (0, '--', '', '', '', '', '', '', 0, 0, 0, 0, 0, '', '', 0, 0, 0, '20010101', 0, '20010101')"
    rs.Close
    
    ' genera moneda pesos
    rs.Open "select * from monedas where cvemoneda = 1", de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount <= 0 Then de.cn.Execute "insert monedas values (1, 'Pesos', 'MX')"
    rs.Close
    
    ' genera proveedor
    rs.Open "select * from proveedores where cveproveedor = 0", de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount <= 0 Then de.cn.Execute "insert proveedores values (0, '--', '', '', '', '', 0, '', 0, 0, '', '', '', '', 0, 0, '20010101', 0, '20010101')"
    rs.Close
    
     ' genera material cero
    rs.Open "select * from clasesMP where cveclase = 0", de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount <= 0 Then de.cn.Execute "insert clasesmp values (0, '-', 0, '20010101', 0, '20010101')"
    rs.Close
    
    ' genera unidadesmat
    rs.Open "select * from unidadesMP where cveunidad = 0", de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount <= 0 Then de.cn.Execute "insert unidadesMP values (0, '--', 0, '20010101', 0, '20010101')"
    rs.Close
    
    ' genera tipo de material
    rs.Open "select * from tipomateriales where cvetipomat = 0", de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount <= 0 Then de.cn.Execute "insert tipomateriales values (0, '-', 0, '" & FechaYHoraServidor & "', 0, '20010101')"
    rs.Close
    
    ' genera material cero
    rs.Open "select * from materiales where cvematerial = 0", de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount <= 0 Then de.cn.Execute "insert materiales values (0, '-', 0, 0, 0, 1, 1, 0, '', 0, 0, 0, 0, 0, '', 0, 0, 0, 0, 0, '', '" & FechaYHoraServidor & "', 0, '20010101')"
    rs.Close
    Me.Caption = Me.Caption + " " + VarRSNube + " " + VarVersion + "             Usuario: " + varUsInicial
End Sub

Private Sub Form_Terminate()
Dim cnLicencia As ADODB.Connection
    Set cnLicencia = New ADODB.Connection
    cnLicencia.ConnectionString = CnNube
    'cnLicencia.ConnectionString = "Provider=MSOLEDBSQL;Server=mssql-124753-0.cloudclusters.net,17954;Database=Licencias;UID=Infoserv;PWD=Sa180570*;"
    
    cnLicencia.Open
  
cnLicencia.Execute "update estatuslicencias set conexionesactivas=CONEXIONESACTIVAS-1 where cvesistema=1 and cveempresa=" & varEmpresaNube & " and conexionesactivas>0"
de.cn.Execute "UPDATE SESIONESABIERTAS SET SALIDA='" & FechaYHoraServidor & "' WHERE SESION= '" & Sesion & "' AND USUARIO= " & varUsuario & ""
cnLicencia.Close

End
End Sub
