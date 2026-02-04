VERSION 5.00
Object = "{F856EC8B-F03C-4515-BDC6-64CBD617566A}#8.0#0"; "fpSPR80.OCX"
Begin VB.Form frmClientes 
   BackColor       =   &H00BF6624&
   Caption         =   "Clientes"
   ClientHeight    =   9435
   ClientLeft      =   165
   ClientTop       =   555
   ClientWidth     =   13890
   LinkTopic       =   "Form1"
   ScaleHeight     =   9435
   ScaleWidth      =   13890
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox txtcomision 
      Height          =   320
      Left            =   1500
      TabIndex        =   60
      Top             =   7575
      Width           =   795
   End
   Begin VB.TextBox txtDescCorta 
      Height          =   320
      Left            =   1485
      TabIndex        =   1
      Top             =   1875
      Width           =   5070
   End
   Begin VB.CheckBox chkBaja 
      BackColor       =   &H00BF6624&
      Caption         =   "Baja"
      ForeColor       =   &H00FFFFFF&
      Height          =   240
      Left            =   1500
      TabIndex        =   57
      Top             =   8025
      Width           =   915
   End
   Begin VB.CommandButton btnUltimo 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Último"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   4170
      MaskColor       =   &H80000013&
      Picture         =   "frmClientes.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   24
      Top             =   8475
      Width           =   760
   End
   Begin VB.CommandButton btnPrimero 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Primero"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   1875
      Picture         =   "frmClientes.frx":08CA
      Style           =   1  'Graphical
      TabIndex        =   21
      Top             =   8475
      Width           =   760
   End
   Begin VB.CommandButton btnAnterior 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Anterior"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   2640
      Picture         =   "frmClientes.frx":1194
      Style           =   1  'Graphical
      TabIndex        =   22
      Top             =   8475
      Width           =   760
   End
   Begin VB.CommandButton btnSiguiente 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Siguiente"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   3405
      MaskColor       =   &H80000013&
      Picture         =   "frmClientes.frx":1A5E
      Style           =   1  'Graphical
      TabIndex        =   23
      Top             =   8475
      Width           =   760
   End
   Begin VB.TextBox txtDescuento 
      Height          =   320
      Left            =   1500
      TabIndex        =   20
      Top             =   7200
      Width           =   795
   End
   Begin VB.CommandButton btnBuscaEstado 
      BackColor       =   &H00FFFFFF&
      Height          =   330
      Left            =   2220
      Picture         =   "frmClientes.frx":2328
      Style           =   1  'Graphical
      TabIndex        =   11
      Top             =   4725
      Width           =   495
   End
   Begin VB.TextBox txtEstado 
      Height          =   320
      Left            =   1500
      TabIndex        =   10
      Top             =   4725
      Width           =   615
   End
   Begin VB.CommandButton btnBuscaPais 
      BackColor       =   &H00FFFFFF&
      Height          =   330
      Left            =   2220
      Picture         =   "frmClientes.frx":25F8
      Style           =   1  'Graphical
      TabIndex        =   9
      Top             =   4380
      Width           =   495
   End
   Begin VB.TextBox txtPais 
      Height          =   320
      Left            =   1515
      TabIndex        =   8
      Top             =   4380
      Width           =   615
   End
   Begin VB.TextBox txtCP 
      Height          =   320
      Left            =   1500
      TabIndex        =   6
      Top             =   3630
      Width           =   1260
   End
   Begin VB.CommandButton btnBuscarCiudad 
      BackColor       =   &H00FFFFFF&
      Height          =   330
      Left            =   2220
      Picture         =   "frmClientes.frx":28C8
      Style           =   1  'Graphical
      TabIndex        =   13
      Top             =   5085
      Width           =   495
   End
   Begin VB.TextBox txtCorreo 
      Height          =   320
      Left            =   1500
      TabIndex        =   19
      Top             =   6825
      Width           =   5070
   End
   Begin VB.TextBox txtTelefono 
      Height          =   320
      Left            =   1500
      TabIndex        =   18
      Top             =   6480
      Width           =   5070
   End
   Begin VB.TextBox txtVendedor 
      Height          =   320
      Left            =   1500
      TabIndex        =   16
      Top             =   6135
      Width           =   615
   End
   Begin VB.TextBox txtLimiteCredito 
      Height          =   320
      Left            =   1500
      TabIndex        =   15
      Top             =   5790
      Width           =   1395
   End
   Begin VB.TextBox txtPlazoCredito 
      Height          =   320
      Left            =   1500
      TabIndex        =   14
      Top             =   5445
      Width           =   795
   End
   Begin VB.TextBox txtCiudad 
      Height          =   320
      Left            =   1500
      TabIndex        =   12
      Top             =   5070
      Width           =   615
   End
   Begin VB.TextBox txtLocalidad 
      Height          =   320
      Left            =   1500
      TabIndex        =   7
      Top             =   3975
      Width           =   5070
   End
   Begin VB.TextBox txtColonia 
      Height          =   320
      Left            =   1500
      TabIndex        =   5
      Top             =   3285
      Width           =   5070
   End
   Begin VB.TextBox txtNumInt 
      Height          =   320
      Left            =   1500
      TabIndex        =   4
      Top             =   2940
      Width           =   1785
   End
   Begin VB.TextBox txtNumExt 
      Height          =   320
      Left            =   1500
      TabIndex        =   3
      Top             =   2595
      Width           =   1785
   End
   Begin VB.TextBox txtCalle 
      Height          =   320
      Left            =   1500
      TabIndex        =   2
      Top             =   2250
      Width           =   5070
   End
   Begin VB.CommandButton btnBuscaVendedor 
      BackColor       =   &H00FFFFFF&
      Height          =   330
      Left            =   2220
      Picture         =   "frmClientes.frx":2B98
      Style           =   1  'Graphical
      TabIndex        =   17
      Top             =   6135
      Width           =   495
   End
   Begin VB.TextBox txtClave 
      Height          =   320
      Left            =   930
      TabIndex        =   32
      Top             =   1050
      Width           =   840
   End
   Begin VB.TextBox txtNombre 
      Height          =   320
      Left            =   1500
      TabIndex        =   0
      Top             =   1500
      Width           =   5070
   End
   Begin VB.CommandButton btnBorrar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Eliminar"
      Height          =   735
      Left            =   2160
      Picture         =   "frmClientes.frx":2E68
      Style           =   1  'Graphical
      TabIndex        =   28
      Top             =   5
      Width           =   735
   End
   Begin VB.CommandButton btnSalir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Salir"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   4725
      Picture         =   "frmClientes.frx":32F1
      Style           =   1  'Graphical
      TabIndex        =   31
      Top             =   5
      Width           =   735
   End
   Begin VB.CommandButton btnGuardar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Guardar"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   1440
      Picture         =   "frmClientes.frx":380C
      Style           =   1  'Graphical
      TabIndex        =   27
      Top             =   5
      Width           =   735
   End
   Begin VB.CommandButton btnBuscar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Buscar"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   720
      Picture         =   "frmClientes.frx":3DF7
      Style           =   1  'Graphical
      TabIndex        =   26
      Top             =   5
      Width           =   735
   End
   Begin VB.CommandButton btnNuevo 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Nuevo"
      Height          =   735
      Left            =   0
      Picture         =   "frmClientes.frx":4254
      Style           =   1  'Graphical
      TabIndex        =   25
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnMostrar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Mostrar"
      CausesValidation=   0   'False
      DragIcon        =   "frmClientes.frx":4B1E
      Height          =   735
      Left            =   3675
      MaskColor       =   &H8000000D&
      Picture         =   "frmClientes.frx":53E8
      Style           =   1  'Graphical
      TabIndex        =   30
      ToolTipText     =   "Imprimir"
      Top             =   5
      Width           =   735
   End
   Begin VB.CommandButton btnImprimir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Imprimir"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   2940
      MaskColor       =   &H8000000D&
      Picture         =   "frmClientes.frx":5CB2
      Style           =   1  'Graphical
      TabIndex        =   29
      ToolTipText     =   "Imprimir"
      Top             =   5
      Width           =   735
   End
   Begin FPSpreadADO.fpSpread sprDet 
      Height          =   7875
      Left            =   6750
      TabIndex        =   33
      Top             =   1020
      Width           =   6585
      _Version        =   524288
      _ExtentX        =   11615
      _ExtentY        =   13891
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
      SpreadDesigner  =   "frmClientes.frx":657C
   End
   Begin VB.Label Label22 
      BackStyle       =   0  'Transparent
      Caption         =   "$"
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
      Left            =   2325
      TabIndex        =   62
      Top             =   7575
      Width           =   180
   End
   Begin VB.Label Label21 
      BackStyle       =   0  'Transparent
      Caption         =   "Comision x Par:"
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
      TabIndex        =   61
      Top             =   7575
      Width           =   1380
   End
   Begin VB.Label Label20 
      BackStyle       =   0  'Transparent
      Caption         =   "Desc. corta:"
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
      Left            =   150
      TabIndex        =   59
      Top             =   1920
      Width           =   1170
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
      Left            =   180
      TabIndex        =   58
      Top             =   8040
      Width           =   1080
   End
   Begin VB.Label Label18 
      BackStyle       =   0  'Transparent
      Caption         =   "%"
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
      Left            =   2325
      TabIndex        =   56
      Top             =   7275
      Width           =   255
   End
   Begin VB.Label Label17 
      BackStyle       =   0  'Transparent
      Caption         =   "Descuento:"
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
      Left            =   180
      TabIndex        =   55
      Top             =   7230
      Width           =   1155
   End
   Begin VB.Label lblEstado 
      BackStyle       =   0  'Transparent
      ForeColor       =   &H8000000E&
      Height          =   255
      Left            =   2760
      TabIndex        =   54
      Top             =   4785
      Width           =   3795
   End
   Begin VB.Label Label16 
      BackStyle       =   0  'Transparent
      Caption         =   "Estado:"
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
      Left            =   180
      TabIndex        =   53
      Top             =   4815
      Width           =   705
   End
   Begin VB.Label lblPais 
      BackStyle       =   0  'Transparent
      ForeColor       =   &H8000000E&
      Height          =   255
      Left            =   2820
      TabIndex        =   52
      Top             =   4440
      Width           =   3795
   End
   Begin VB.Label Label15 
      BackStyle       =   0  'Transparent
      Caption         =   "Pais:"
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
      Left            =   180
      TabIndex        =   51
      Top             =   4440
      Width           =   675
   End
   Begin VB.Label Label14 
      BackStyle       =   0  'Transparent
      Caption         =   "CP:"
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
      Left            =   180
      TabIndex        =   50
      Top             =   3720
      Width           =   465
   End
   Begin VB.Label lblCiudad 
      BackStyle       =   0  'Transparent
      ForeColor       =   &H8000000E&
      Height          =   315
      Left            =   2760
      TabIndex        =   49
      Top             =   5085
      Width           =   3780
   End
   Begin VB.Label Label13 
      BackStyle       =   0  'Transparent
      Caption         =   "Correo :"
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
      Left            =   180
      TabIndex        =   48
      Top             =   6915
      Width           =   840
   End
   Begin VB.Label Label12 
      BackStyle       =   0  'Transparent
      Caption         =   "Telefono:"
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
      Left            =   180
      TabIndex        =   47
      Top             =   6570
      Width           =   915
   End
   Begin VB.Label Label11 
      BackStyle       =   0  'Transparent
      Caption         =   "Vendedor:"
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
      Left            =   180
      TabIndex        =   46
      Top             =   6225
      Width           =   990
   End
   Begin VB.Label Label10 
      BackStyle       =   0  'Transparent
      Caption         =   "Limite crédito:"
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
      Left            =   180
      TabIndex        =   45
      Top             =   5880
      Width           =   1290
   End
   Begin VB.Label Label9 
      BackStyle       =   0  'Transparent
      Caption         =   "Plazo Credito:"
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
      Left            =   180
      TabIndex        =   44
      Top             =   5505
      Width           =   1305
   End
   Begin VB.Label Label8 
      BackStyle       =   0  'Transparent
      Caption         =   "Ciudad:"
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
      Left            =   180
      TabIndex        =   43
      Top             =   5175
      Width           =   690
   End
   Begin VB.Label Label7 
      BackStyle       =   0  'Transparent
      Caption         =   "Localidad:"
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
      Left            =   180
      TabIndex        =   42
      Top             =   4065
      Width           =   990
   End
   Begin VB.Label Label6 
      BackStyle       =   0  'Transparent
      Caption         =   "Colonia:"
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
      Left            =   180
      TabIndex        =   41
      Top             =   3375
      Width           =   765
   End
   Begin VB.Label Label5 
      BackStyle       =   0  'Transparent
      Caption         =   "Num Int:"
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
      Left            =   180
      TabIndex        =   40
      Top             =   3030
      Width           =   765
   End
   Begin VB.Label Label4 
      BackStyle       =   0  'Transparent
      Caption         =   "Num Ext:"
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
      Left            =   180
      TabIndex        =   39
      Top             =   2685
      Width           =   840
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "Calle:"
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
      Left            =   180
      TabIndex        =   38
      Top             =   2340
      Width           =   540
   End
   Begin VB.Label lblVendedor 
      BackStyle       =   0  'Transparent
      ForeColor       =   &H8000000E&
      Height          =   315
      Left            =   2760
      TabIndex        =   37
      Top             =   6135
      Width           =   2655
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Clave:"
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
      Left            =   165
      TabIndex        =   36
      Top             =   1095
      Width           =   585
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "Nombre:"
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
      Left            =   165
      TabIndex        =   35
      Top             =   1545
      Width           =   795
   End
   Begin VB.Label lblIndica 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "NUEVO"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000E&
      Height          =   375
      Left            =   2100
      TabIndex        =   34
      Top             =   1050
      Width           =   1935
   End
End
Attribute VB_Name = "frmClientes"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim rsNavega As ADODB.Recordset
Dim varFiltraGrid As Boolean
Dim varLlenaGrid As Boolean

Private Sub LlenaGrid()
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    Dim r As Double
    Dim varFiltro As String
    
    If varFiltraGrid Then If Trim(txtNombre) <> "" Then varFiltro = "where cliente like'%" & Trim(txtNombre) & "%'"
    rs.Open "select cvecliente as clave, cliente as descripcion from clientes " & varFiltro & " order by vendedor", de.cn, adOpenKeyset, adLockReadOnly
    
    sprDet.MaxRows = 0
    
    If rs.RecordCount > 0 Then
        rs.MoveFirst
        r = 1
        
        With sprDet
            .MaxRows = rs.RecordCount
            
            Do While Not rs.EOF
                .Row = r
                
                .Col = 1: .Text = rs!Clave
                .Col = 2: .Text = rs!Descripcion
                
                r = r + 1
                rs.MoveNext
            Loop
        End With
    End If
    
    varFiltraGrid = False
    varLlenaGrid = False
End Sub

Private Sub MuestraDatos()
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    
    rs.Open "select isnull(cl.comisionxpar,0) as comisionxpar, cl.cveCliente as clave, cl.Cliente as descripcion, cl.desccorta,calle, cl.numext, cl.numint, cl.colonia, cl.localidad, cl.ciudad as cveCiudad,cd.Ciudad, cl.PlazoCredito, cl.LimiteCredito, cl.Vendedor as cveVendedor, v.Vendedor, cl.Telefono, cl.CorreoElectronico, cl.cp, cd.Estado as cveEstado, e.estado, e.Pais as cvePais, p.Pais, cl.descuento, cl.baja " & _
    "from Clientes cl " & _
    "inner join  ciudades cd on cd.cveCiudad  = cl.Ciudad " & _
    "inner join  Vendedores v on  cl.Vendedor = v.cveVendedor " & _
    "left join Estados e on cd.Estado = e.cveEstado " & _
    "left join Paises p on e.pais = p.cvePais " & _
    "Where cveCliente = " & Val(txtClave.Text), de.cn, adOpenKeyset, adLockReadOnly
    
    If rs.RecordCount > 0 Then
        txtClave.Text = rs!Clave
        txtNombre.Text = rs!Descripcion
        txtDescCorta = rs!DESCCORTA
        txtCalle.Text = rs!calle
        txtNumExt.Text = rs!numext
        txtNumInt.Text = rs!numint
        txtColonia.Text = rs!colonia
        txtLocalidad.Text = rs!Localidad
        txtCP.Text = rs!CP
        txtPais.Text = rs!cvepais
        lblPais = rs!pais
        txtEstado.Text = rs!cveestado
        lblEstado = rs!estado
        txtCiudad.Text = rs!cveciudad
        lblCiudad = rs!ciudad
        txtPlazoCredito.Text = rs!plazocredito
        txtLimiteCredito.Text = rs!limitecredito
        txtVendedor.Text = rs!cvevendedor
        lblVendedor = rs!vendedor
        txtTelefono.Text = rs!telefono
        txtCorreo.Text = rs!correoelectronico
        txtDescuento = rs!descuento
        txtComision = rs!comisionxpar
        chkBaja.Value = rs!baja
        
        rsNavega.Requery
        If rsNavega.RecordCount >= 1 Then rsNavega.Find "clave = " & Val(txtClave)
        
        lblIndica.Caption = "EDITAR"
    Else
        btnNuevo_Click
    End If
End Sub

Private Sub limpiaObjetos()
    txtNombre.Text = ""
    txtDescCorta = ""
    txtCalle.Text = ""
    txtNumExt.Text = ""
    txtNumInt.Text = ""
    txtColonia.Text = ""
    txtCP.Text = ""
    txtLocalidad.Text = ""
    txtPais = ""
    lblPais = ""
    txtEstado = ""
    lblEstado = ""
    txtCiudad.Text = ""
    txtPlazoCredito.Text = ""
    txtLimiteCredito.Text = ""
    txtVendedor.Text = ""
    txtTelefono.Text = ""
    txtCorreo.Text = ""
    txtDescuento = ""
    chkBaja.Value = 0
    txtComision = ""
    lblIndica.Caption = "NUEVO"
End Sub

Private Sub btnAnterior_Click()
    On Error GoTo error
    'lblIndica.Caption = ""
    If rsNavega.RecordCount > 0 Then
        rsNavega.MovePrevious
        If rsNavega.BOF Then rsNavega.MoveFirst
        
        txtClave = rsNavega!Clave
        MuestraDatos
        
        varLlenaGrid = True
        LlenaGrid
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnBorrar_Click()
    On Error GoTo error
    
    If lblIndica <> "EDITAR" Then MsgBox "No está en modo de consulta. Proceso cancelado", vbCritical, "Mensaje": Exit Sub
    If Val(txtClave) = 0 Then MsgBox "La clave cero es reservada para el sistema, no se permite eliminarla. Proceso cancelado": Exit Sub
    
    Dim varResp As Integer
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    varResp = MsgBox("Confirme que desea eliminar el registro", vbYesNo, "¡ Advertencia !!")
    If varResp = 7 Then Exit Sub
    
    rs.Open "Select * from Clientes where cvecliente = " & Val(Trim(txtClave)), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount = 0 Then
        MsgBox "No existe registro con esta clave: " & Trim(txtClave), vbExclamation, "Mensaje"
        Exit Sub
    End If
    rs.Close
    
    rs.Open "select * from encpedidos where cliente = " & Val(Trim(txtClave)), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        MsgBox "El registro está siendo utilizado actualmente en pedidos por lo que no se permite eliminar", vbExclamation, "Mensaje"
        Exit Sub
    End If
    rs.Close
    
    rs.Open "select * from encFacturas where cliente= " & Val(Trim(txtClave)), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        MsgBox "El registro está siendo utilizado actualmente en facturas por lo que no se permite eliminar", vbExclamation, "Mensaje"
        Exit Sub
    End If
    rs.Close
    
    rs.Open "select * from cargosCli where cliente= " & Val(Trim(txtClave)), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        MsgBox "El registro está siendo utilizado actualmente en cobranza por lo que no se permite eliminar", vbExclamation, "Mensaje"
        Exit Sub
    End If
    rs.Close
    
    rs.Open "select * from productos where cliente= " & Val(Trim(txtClave)), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        MsgBox "El registro está siendo utilizado actualmente en productos por lo que no se permite eliminar", vbExclamation, "Mensaje"
        Exit Sub
    End If
    
    de.cn.Execute "delete clientes where cveCliente = " & Val(Trim(txtClave))
    
    rsNavega.Requery
    
    LlenaGrid
    btnNuevo_Click
    
    MsgBox "Registro eliminado con éxito", vbInformation, "Mensaje"
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"

End Sub

Private Sub btnBuscar_Click()
    On Error GoTo error

    varAyudaCatalogo = "Clientes"
    frmAyudaCatalogos.Show 1 ' EL 1 ES PARA INDICAR QUE SE ABRA EN MODO MODAL PARA CUANDO SE CIERRE CONTINÚE EJECUTANDO LAS INSTRUCCIÓN SIGUIENTE EN ESTE CÓDIGO
    If varcveAyuda = "" Then Exit Sub
    txtClave = varcveAyuda
    MuestraDatos
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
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

Private Sub btnBuscaVendedor_Click()
    On Error GoTo error

    varAyudaCatalogo = "Vendedores"
    frmAyudaCatalogos.Show 1 ' EL 1 ES PARA INDICAR QUE SE ABRA EN MODO MODAL PARA CUANDO SE CIERRE CONTINÚE EJECUTANDO LAS INSTRUCCIÓN SIGUIENTE EN ESTE CÓDIGO
    txtVendedor = varcveAyuda
    lblVendedor = varDescAyuda
    Exit Sub
    
error:
    MsgBox Err.Description
End Sub

Private Sub btnGuardar_Click()
    On Error GoTo error
    
    Dim varTrans As Boolean
    Dim varEnUso As Boolean
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    varTrans = False
    varEnUso = False
    
    If Trim(txtNombre.Text) = "" Then MsgBox "Debe capturar la descripción", vbExclamation, "Mensaje": txtNombre.SetFocus: Exit Sub
    If Val(Format(txtDescuento, "#0.00")) > 100 Or Val(Format(txtDescuento, "#0.00")) < 0 Then MsgBox "Descuento no válido, verifique el dato", vbCritical, "Mensaje": txtDescuento.SetFocus: Exit Sub
    
    de.cn.BeginTrans
    varTrans = True
    
    If lblIndica = "NUEVO" Then    '   SI ES REGISTRO NUEVO
        rs.Open "select * from clientes where upper(cliente) = '" & UCase(Trim(txtNombre)) & "'", de.cn, adOpenKeyset, adLockReadOnly
        If rs.RecordCount > 0 Then    ' VERIFICA LA DESCRIPCIÓN PARA NO DUPLICARLA
            MsgBox "Ya existe un registro con esta descripción", vbExclamation, "Mensaje"
            txtNombre.SetFocus
            de.cn.RollbackTrans
            varTrans = False
            Exit Sub
        End If
        rs.Close
        
        rs.Open "select isnull(max(cvecliente), 0) + 1 as claveNueva from clientes", de.cn, adOpenKeyset, adLockReadOnly
        
        de.cn.Execute "insert clientes values (" & rs!clavenueva & ", '" & Trim(txtNombre) & "', '" & Trim(txtDescCorta) & "', '" & Trim(txtCalle) & "','" & Trim(txtNumExt) & "', '" & txtNumInt & "', '" & Trim(txtColonia) & "' , '" & Trim(txtLocalidad) & "',  '" & Trim(txtCP) & "',   " & Val(txtCiudad) & ", " & Val(txtPlazoCredito) & ", " & Val(txtLimiteCredito) & ", '" & Trim(txtVendedor) & "'   ,'" & Trim(txtTelefono) & "', '" & Trim(txtCorreo) & "', " & Val(Format(txtDescuento, "#0.00")) & ", 0, " & varUsuario & ", '" & FechaYHoraServidor & "', 0 , '20010101'," & Val(Format(txtComision, "#0.00")) & ")"
        
        de.cn.CommitTrans
         
        varTrans = False
        
        MsgBox "Cliente ALMACENADO con éxito", vbInformation, "Mensaje"
        If lblIndica = "NUEVO" Then
        Dim RespRS
        RespRS = MsgBox("Desea dar de Alta una Razón Social?", vbYesNo, "CCalzado")
        If RespRS = vbYes Then
            frmRazonesSociales.Show
            ''frmRazonesSociales.btnNuevo_Click
            frmRazonesSociales.txtCliente = rs!clavenueva
            frmRazonesSociales.txtCliente_Validate False
            With frmRazonesSociales
                .txtRazonSocial = txtNombre
                .txtCalle = txtCalle
                .txtNumExt = txtNumExt
                .txtNumInt = txtNumInt
                .txtColonia = txtColonia
                .txtCP = txtCP
                .txtLocalidad = txtLocalidad
                .txtPais = txtPais
                .txtEstado = txtEstado
                .txtCiudad = txtCiudad
                .txtTelefono = txtTelefono
                .txtCorreo = txtCorreo
                Me.Hide
                
            End With
            
        End If
        End If
       
    Else    ' SI ES MODIFICAR
        If Val(txtClave) = 0 Then MsgBox "Registro reservado para el sistema, no se permite su modificación.", vbCritical, "Mensaje": de.cn.RollbackTrans: Exit Sub
        
        '  VALIDAR QUE NO EXISTA UNA DESCRIPCION IGUAL A LA QUE SE DESEA MODIFICAR
        rs.Open "select cliente from clientes where cvecliente <> " & Val(txtClave) & " and cliente = '" & Trim(txtNombre) & "'", de.cn, adOpenKeyset, adLockReadOnly
        If rs.RecordCount > 0 Then
            MsgBox "Ya existe un registro con estra descripción", vbExclamation, "Mensaje"
            de.cn.RollbackTrans
            Exit Sub
        End If
        rs.Close
        
            rs.Open "select * from encpedidos where cliente = " & Val(Trim(txtClave)), de.cn, adOpenKeyset, adLockReadOnly
        If rs.RecordCount > 0 Then
            MsgBox "El registro está siendo utilizado actualmente en pedidos por lo que no se permite modificar el nombre", vbExclamation, "Mensaje"
            varEnUso = True
        End If
        rs.Close
        
        rs.Open "select * from cargosCli where cliente= " & Val(Trim(txtClave)), de.cn, adOpenKeyset, adLockReadOnly
        If rs.RecordCount > 0 Then
            MsgBox "El registro está siendo utilizado actualmente en cobranza por lo que no se permite modificar nombre", vbExclamation, "Mensaje"
            varEnUso = True
        End If
        rs.Close
        
        rs.Open "select * from encfacturas where cliente= " & Val(Trim(txtClave)), de.cn, adOpenKeyset, adLockReadOnly
        If rs.RecordCount > 0 Then
            MsgBox "El registro está siendo utilizado actualmente en facturas por lo que no se permite modificar nombre", vbExclamation, "Mensaje"
            varEnUso = True
        End If
        rs.Close
        
        rs.Open "select * from productos where cliente= " & Val(Trim(txtClave)), de.cn, adOpenKeyset, adLockReadOnly
        If rs.RecordCount > 0 Then
            MsgBox "El registro está siendo utilizado actualmente en productos por lo que no se permite modificar nombre", vbExclamation, "Mensaje"
            varEnUso = True
        End If
        
        If varEnUso = True Then
            de.cn.Execute "update clientes set comisionxpar=" & Val(Format(txtComision, "#0.00")) & ", desccorta = '" & Trim(txtDescCorta) & "', calle = '" & Trim(txtCalle) & "', numext = '" & Trim(txtNumExt) & "', numint =  '" & txtNumInt & "', colonia = '" & Trim(txtColonia) & "', cp = '" & Trim(txtCP) & "', localidad = '" & Trim(txtLocalidad) & "', ciudad =  " & Val(txtCiudad) & ",  plazocredito = " & Val(txtPlazoCredito) & ", limitecredito = " & Val(txtLimiteCredito) & ", vendedor = " & Val(txtVendedor) & ", telefono = '" & Trim(txtTelefono) & "', correoelectronico = '" & Trim(txtCorreo) & "', descuento = " & Val(Format(txtDescuento, "#0.00")) & ", baja = " & chkBaja.Value & ", usuariomod  = " & varUsuario & ",  fechamod = '" & FechaYHoraServidor & "' where cvecliente = " & Val(txtClave)
        Else
            de.cn.Execute "update clientes set comisionxpar=" & Val(Format(txtComision, "#0.00")) & ",cliente = '" & Trim(txtNombre) & "', desccorta = '" & Trim(txtDescCorta) & "', calle = '" & Trim(txtCalle) & "', numext = '" & Trim(txtNumExt) & "', numint =  '" & txtNumInt & "', colonia = '" & Trim(txtColonia) & "', cp = '" & Trim(txtCP) & "', localidad = '" & Trim(txtLocalidad) & "', ciudad =  " & Val(txtCiudad) & ",  plazocredito = " & Val(txtPlazoCredito) & ", limitecredito = " & Val(txtLimiteCredito) & ", vendedor = " & Val(txtVendedor) & ", telefono = '" & Trim(txtTelefono) & "', correoelectronico = '" & Trim(txtCorreo) & "', descuento = " & Val(Format(txtDescuento, "#0.00")) & ", baja = " & chkBaja.Value & ", usuariomod  = " & varUsuario & ",  fechamod = '" & FechaYHoraServidor & "' where cvecliente = " & Val(txtClave)
        End If
              
        de.cn.CommitTrans
        
        varTrans = False
        
        MsgBox "Registro MODIFICADO con éxito", vbInformation, "Mensaje"
    End If
    
    rsNavega.Requery
    rsNavega.MoveLast
    
    btnNuevo_Click
    LlenaGrid
    Exit Sub
    
error:
    If varTrans Then
        de.cn.RollbackTrans
    End If
    MsgBox "Proceso cancelado. Error: " & error, vbCritical, "Mensaje"
End Sub

Private Sub btnImprimir_Click()
    On Error GoTo error
    With arCatalogos
        .adoDatos.ConnectionString = de.cn.ConnectionString
        .adoDatos.Source = "select cvecliente as clave, cliente as descripcion from clientes"
    
        .PageSettings.LeftMargin = 800
        .PageSettings.RightMargin = 50
        .PageSettings.TopMargin = 800
        .PageSettings.BottomMargin = 200
        
        .lblTitulo = "Catálogo de Clientes"
        .lblFecImp = Date + Time
        .Show
    End With
    
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnMostrar_Click()
    On Error GoTo error
    varFiltraGrid = False
    LlenaGrid
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnNuevo_Click()
    On Error GoTo error
    Dim objform As Form
    txtClave = ""
    limpiaObjetos
    For Each objform In Forms
        If objform.Name = "frmClientes" Then
            If objform.Visible = True Then
                txtNombre.SetFocus
            End If

        End If
    Next
    
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnPrimero_Click()
    On Error GoTo error
    
    If rsNavega.RecordCount > 0 Then
        rsNavega.MoveFirst
        txtClave = rsNavega!Clave
        MuestraDatos
        
        varLlenaGrid = True
        LlenaGrid
    End If

    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnSalir_Click()
    Unload Me
End Sub

Private Sub btnSiguiente_Click()
    On Error GoTo error
    If rsNavega.RecordCount > 0 Then
        rsNavega.MoveNext
        If rsNavega.EOF Then rsNavega.MoveLast
        txtClave = rsNavega!Clave
        MuestraDatos
        
        varLlenaGrid = True
        LlenaGrid
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnUltimo_Click()
     On Error GoTo error
    If rsNavega.RecordCount > 0 Then
        rsNavega.MoveLast
        txtClave = rsNavega!Clave
        MuestraDatos
        
        varLlenaGrid = True
        LlenaGrid
    End If
    
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub Form_Load()
    On Error GoTo error
    Set rsNavega = New ADODB.Recordset
    
    rsNavega.Open "select cveCliente as clave from clientes order by cvecliente", de.cn, adOpenKeyset, adLockReadOnly
    
    'If rsNavega.RecordCount > 0 Then rsNavega.MoveFirst: txtClave = rsNavega!clave: MuestraDatos
    
    varFiltraGrid = False
    varLlenaGrid = True
    LlenaGrid
    varLlenaGrid = False
    
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub Form_Resize()
    On Error Resume Next
    
    sprDet.Height = Me.Height - 2200
    sprDet.Width = Me.Width - 6600

End Sub

Private Sub sprDet_DblClick(ByVal Col As Long, ByVal Row As Long)
    On Error GoTo error
    With sprDet
        If .MaxRows > 0 Then
            .Row = Row
            .Col = 1
            txtClave = Val(.Text)
            rsNavega.Requery
            rsNavega.MoveFirst
            rsNavega.Find " clave = " & Val(.Text)
            txtClave_Validate True
            
            varLlenaGrid = False
        End If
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
            If Trim(txtEstado) <> "" Then
                varAyudaCatalogo = "Ciudades"
                varcveAyuda = ""
                varAyudaFiltro = Val(txtEstado)
                frmAyudaCatalogos.Show 1
                txtCiudad = varcveAyuda
            End If
        End If
        
        txtCiudad_Validate True
        If Trim(txtCiudad) <> "" Then txtPlazoCredito.SetFocus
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
        txtPlazoCredito.SetFocus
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
        If Trim(txtClave) = "" Then
            varAyudaCatalogo = "Clientes"
            frmAyudaCatalogos.Show 1
            txtClave = varcveAyuda
        End If
    
        txtClave_Validate True
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtClave_Validate(Cancel As Boolean)
    On Error GoTo error
    If Trim(txtClave) = "" Then Exit Sub
    
    MuestraDatos
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtColonia_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtCP.SetFocus: Exit Sub
End Sub

Private Sub txtComision_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then btnGuardar.SetFocus: Exit Sub
    
    ValidaSoloNumero KeyAscii
    ValidaDoblePunto txtComision, KeyAscii
End Sub

Private Sub txtCorreo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtDescuento.SetFocus: Exit Sub
End Sub

Private Sub txtCP_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtLocalidad.SetFocus: Exit Sub
End Sub

Private Sub txtDescCorta_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If KeyAscii = 13 Then txtCalle.SetFocus: Exit Sub
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtDescuento_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtComision.SetFocus: Exit Sub
    
    ValidaSoloNumero KeyAscii
    ValidaDoblePunto txtDescuento, KeyAscii
End Sub

Private Sub txtLimiteCredito_KeyPress(KeyAscii As Integer)
   On Error GoTo error
    If KeyAscii = 13 Then
       txtVendedor.SetFocus
    Exit Sub
    End If
    
    ValidaSoloNumero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtLocalidad_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtPais.SetFocus: Exit Sub
End Sub

Private Sub txtNombre_Change()
    If varLlenaGrid Then LlenaGrid
End Sub

Private Sub txtNombre_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If KeyAscii = 13 Then txtDescCorta.SetFocus: Exit Sub
    
    varFiltraGrid = True
    varLlenaGrid = True
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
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


Private Sub txtPlazoCredito_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If KeyAscii = 13 Then
       txtLimiteCredito.SetFocus
    Exit Sub
    End If
    
    ValidaSoloNumero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtTelefono_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then txtCorreo.SetFocus: Exit Sub
End Sub

Private Sub txtVendedor_Change()
    lblVendedor = ""
End Sub

Private Sub txtVendedor_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    
    If KeyAscii = 13 Then
        If Trim(txtVendedor) = "" Then
            varAyudaCatalogo = "Vendedores"
            varcveAyuda = ""
            varDescAyuda = ""
            frmAyudaCatalogos.Show 1
            txtVendedor = varcveAyuda
        End If
        
        txtVendedor_Validate True
        txtTelefono.SetFocus
        Exit Sub
    End If
    
    ValidaSoloEntero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtVendedor_Validate(Cancel As Boolean)
    On Error GoTo error
    
    If Trim(txtVendedor) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select cvevendedor as clave, vendedor as descripcion from vendedores where cvevendedor = " & Val(txtVendedor), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtVendedor = rs!Clave
        lblVendedor = rs!Descripcion
    Else
        MsgBox "No existe vendedor con esta clave", vbCritical, "Mensaje"
        txtVendedor = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub
