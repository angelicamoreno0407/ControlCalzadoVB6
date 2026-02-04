VERSION 5.00
Object = "{F856EC8B-F03C-4515-BDC6-64CBD617566A}#8.0#0"; "fpSPR80.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmExplosiónParaODC 
   BackColor       =   &H00BF6624&
   Caption         =   "Form1"
   ClientHeight    =   9435
   ClientLeft      =   165
   ClientTop       =   555
   ClientWidth     =   20370
   FillColor       =   &H00FFFFFF&
   BeginProperty Font 
      Name            =   "MS Sans Serif"
      Size            =   18
      Charset         =   0
      Weight          =   700
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   ForeColor       =   &H008080FF&
   LinkTopic       =   "Form1"
   Picture         =   "frmExplosiónParaODC.frx":0000
   ScaleHeight     =   9435
   ScaleWidth      =   20370
   StartUpPosition =   3  'Windows Default
   Begin VB.TextBox txtAlmacen 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   24
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   4560
      TabIndex        =   25
      Top             =   1680
      Width           =   1575
   End
   Begin VB.CommandButton btnAbrirExp 
      Height          =   1215
      Left            =   6120
      Picture         =   "frmExplosiónParaODC.frx":0903
      Style           =   1  'Graphical
      TabIndex        =   21
      ToolTipText     =   "Abrir explosión"
      Top             =   0
      Visible         =   0   'False
      Width           =   1095
   End
   Begin VB.CommandButton btnCerrar 
      Height          =   1215
      Left            =   5040
      Picture         =   "frmExplosiónParaODC.frx":1283
      Style           =   1  'Graphical
      TabIndex        =   20
      ToolTipText     =   "Cerrar explosión"
      Top             =   0
      Visible         =   0   'False
      Width           =   1095
   End
   Begin VB.CommandButton btnTodas 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Todos"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   2520
      Style           =   1  'Graphical
      TabIndex        =   17
      Top             =   2520
      Width           =   1080
   End
   Begin VB.CommandButton btnNinguno 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Ninguno"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   2520
      Style           =   1  'Graphical
      TabIndex        =   16
      Top             =   2895
      Width           =   1080
   End
   Begin VB.CommandButton btnGuardar 
      BackColor       =   &H00FFFFFF&
      CausesValidation=   0   'False
      Height          =   1215
      Left            =   0
      Picture         =   "frmExplosiónParaODC.frx":1D96
      Style           =   1  'Graphical
      TabIndex        =   14
      ToolTipText     =   "Guardar explosión"
      Top             =   0
      Visible         =   0   'False
      Width           =   1095
   End
   Begin VB.CommandButton btnImReporte 
      Height          =   1215
      Left            =   3840
      Picture         =   "frmExplosiónParaODC.frx":2532
      Style           =   1  'Graphical
      TabIndex        =   13
      ToolTipText     =   "Imprimir explosión"
      Top             =   0
      Visible         =   0   'False
      Width           =   1095
   End
   Begin VB.CommandButton btnImprimirODC 
      BackColor       =   &H00FFFFFF&
      Height          =   1215
      Left            =   2520
      Picture         =   "frmExplosiónParaODC.frx":3202
      Style           =   1  'Graphical
      TabIndex        =   12
      ToolTipText     =   "Imprimir ODC"
      Top             =   0
      Visible         =   0   'False
      Width           =   1215
   End
   Begin FPSpreadADO.fpSpread sprODCGen 
      Height          =   2295
      Left            =   10920
      TabIndex        =   11
      Top             =   1680
      Width           =   9255
      _Version        =   524288
      _ExtentX        =   16325
      _ExtentY        =   4048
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
      MaxCols         =   4
      MaxRows         =   1
      SpreadDesigner  =   "frmExplosiónParaODC.frx":3D08
   End
   Begin VB.CommandButton btnGenerarODC 
      BackColor       =   &H00FFFFFF&
      Height          =   1215
      Left            =   1200
      Picture         =   "frmExplosiónParaODC.frx":4253
      Style           =   1  'Graphical
      TabIndex        =   10
      ToolTipText     =   "Generar Todas las ODC "
      Top             =   0
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.CommandButton btnMostrar 
      BackColor       =   &H00000000&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   855
      Left            =   6360
      Picture         =   "frmExplosiónParaODC.frx":4B56
      Style           =   1  'Graphical
      TabIndex        =   7
      Top             =   3240
      Visible         =   0   'False
      Width           =   3135
   End
   Begin VB.TextBox txtObservaciones 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   570
      Left            =   4080
      TabIndex        =   5
      Top             =   2640
      Width           =   5535
   End
   Begin VB.CommandButton btnGenerar 
      BackColor       =   &H008E0EED&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   855
      Left            =   6360
      Picture         =   "frmExplosiónParaODC.frx":63E0
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   3240
      Width           =   3015
   End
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
      Left            =   4680
      TabIndex        =   0
      Top             =   3360
      Width           =   1575
   End
   Begin MSComCtl2.DTPicker dtpFEntrega 
      Height          =   435
      Left            =   6960
      TabIndex        =   8
      Top             =   1320
      Width           =   2520
      _ExtentX        =   4445
      _ExtentY        =   767
      _Version        =   393216
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      CalendarBackColor=   12583104
      CalendarForeColor=   8388608
      CalendarTitleBackColor=   12582912
      CalendarTitleForeColor=   8388608
      CalendarTrailingForeColor=   4194368
      Format          =   69074945
      CurrentDate     =   43489
   End
   Begin FPSpreadADO.fpSpread sprProgramas 
      Height          =   2745
      Left            =   120
      TabIndex        =   18
      Top             =   1320
      Width           =   2235
      _Version        =   524288
      _ExtentX        =   3942
      _ExtentY        =   4842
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
      SpreadDesigner  =   "frmExplosiónParaODC.frx":79F8
   End
   Begin FPSpreadADO.fpSpread sprDetalle 
      Height          =   5055
      Left            =   0
      TabIndex        =   3
      Top             =   4200
      Width           =   20295
      _Version        =   524288
      _ExtentX        =   35798
      _ExtentY        =   8916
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
      GridColor       =   16711808
      MaxCols         =   13
      MaxRows         =   1
      SpreadDesigner  =   "frmExplosiónParaODC.frx":7F38
   End
   Begin VB.Label Label5 
      BackStyle       =   0  'Transparent
      Caption         =   "Almacen"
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
      Left            =   2400
      TabIndex        =   24
      Top             =   1680
      Width           =   2295
   End
   Begin VB.Label lblAlmacen 
      BackStyle       =   0  'Transparent
      ForeColor       =   &H00FFFFFF&
      Height          =   495
      Left            =   6480
      TabIndex        =   23
      Top             =   1800
      Width           =   3255
   End
   Begin VB.Label lblEstatus 
      BackStyle       =   0  'Transparent
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   24
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   495
      Left            =   14160
      TabIndex        =   22
      Top             =   600
      Visible         =   0   'False
      Width           =   6015
   End
   Begin VB.Label Label4 
      BackStyle       =   0  'Transparent
      Caption         =   "PARA ODC"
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
      Left            =   11040
      TabIndex        =   19
      Top             =   600
      Width           =   4455
   End
   Begin VB.Label Label3 
      BackColor       =   &H00FF0000&
      Caption         =   "                      ORDENES GENERADAS"
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   10920
      TabIndex        =   15
      Top             =   1320
      Width           =   9255
   End
   Begin VB.Label Label11 
      BackStyle       =   0  'Transparent
      Caption         =   "Fecha de entrega:"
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
      Height          =   360
      Left            =   4080
      TabIndex        =   9
      Top             =   1320
      Width           =   2595
   End
   Begin VB.Label lblFCancelada 
      BackStyle       =   0  'Transparent
      Caption         =   "Observaciones:"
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
      Height          =   360
      Left            =   4080
      TabIndex        =   6
      Top             =   2280
      Width           =   2085
   End
   Begin VB.Label Label2 
      Alignment       =   2  'Center
      BackColor       =   &H008E0EED&
      BackStyle       =   0  'Transparent
      Caption         =   "                                              EXPLOSIÓN DE MATERIALES POR PROVEDORES "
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
      Height          =   1215
      Left            =   0
      TabIndex        =   2
      Top             =   0
      Width           =   20415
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
      Left            =   2400
      TabIndex        =   1
      Top             =   3480
      Width           =   2295
   End
End
Attribute VB_Name = "frmExplosiónParaODC"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim varProveedor2 As String
Dim varProveedor As String
Dim varFolio As Double

''CUANDO GUARDE EN LA TABLA EXPLOSIONPORODC, GUARDAREMOS UN ESTATUS QUE SIGNIFICA S = SIN GENERAR
''UNA VES QUE SE HAYA GENERADOLA ORDEN DE COMPRA SE CAMBIARA EL ESTATUS DE LA TABLA EXPLOSIONPORODC  A "G" = Generada4

Private Sub ConsultarPrograma()
     Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    Dim r As Double
    
    If rs.State = 1 Then rs.Close
    rs.Open "Select programa from lotes  where explosion = " & Val(txtExplosion) & " group by programa order by programa ", de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        rs.MoveFirst
        r = 1
        With sprProgramas
            .MaxRows = rs.RecordCount
            Do While Not rs.EOF
                .Row = r
                
                .Col = 1: .Text = rs!Programa
            
                
                r = r + 1
                rs.MoveNext
            Loop
        End With
        sprProgramas.Enabled = False
        btnTodas.Visible = False
        btnNinguno.Visible = False
    End If

End Sub


Private Sub MuestraProgramas()
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    Dim r As Double
    
    sprProgramas.MaxRows = 0
    rs.Open "Select distinct programa from lotes  where explosion = 0 group by programa order by programa ", de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        rs.MoveFirst
        r = 1
        With sprProgramas
            .MaxRows = rs.RecordCount
            Do While Not rs.EOF
                .Row = r
                
                .Col = 1: .Text = rs!Programa
            
                
                r = r + 1
                rs.MoveNext
            Loop
        End With
        
    Else
        MsgBox "No hay PROGRAMAS para explosionar ", vbCritical, "Mensaje": Exit Sub
    End If

End Sub


Private Sub OrdenesGeneradas()
     
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    Dim r As Double
    
    sprODCGen.MaxRows = 0
    
    rs.Open "select p.proveedor as prov ,e.* from EncODCProv  e inner join proveedores p on e.Proveedor = p.cveProveedor where e.tipo = 'A' AND e.explosion =  " & Val(txtExplosion), de.cn, adOpenKeyset, adLockReadOnly
        
    If rs.RecordCount > 0 Then
        rs.MoveFirst
        
        r = 1
        With sprODCGen
            .MaxRows = rs.RecordCount
            Do While Not rs.EOF
                .Row = r
                
                .Col = 1: .Text = rs!Folioodc
                .Col = 2: .Text = rs!Prov
                If rs!Estatus = "A" Then
                 .Col = 3: .Text = "ACTIVA"
                Else
                If rs!Estatus = "G" Then
                    .Col = 3: .Text = "APLICADA"
                Else
                    .Col = 3: .Text = "CANCELADA"
                End If
                End If
                r = r + 1
                rs.MoveNext
            Loop
        End With
        
    Else
        MsgBox "No hay ordenes generadas para mostrar", vbCritical, "Mensaje"
    End If

End Sub


Private Sub ImprimirPDFTodos()

    On Error GoTo error
    Dim oPDF As ActiveReportsPDFExport.ARExportPDF
    Dim rs As ADODB.Recordset
    Dim r As Double
    Set rs = New ADODB.Recordset
    
    Dim rsBus As ADODB.Recordset
    Set rsBus = New ADODB.Recordset
   ' If txtNumOC = "" Then MsgBox "Indique una orden de compra", vbCritical, "MENSAJE": Exit Sub
  
    Dim ret As String
    ' Le pasa la leyenda del cuadro de diálogo y el path inicial
    ret = Buscar_Carpeta(" ... Seleccione una carpeta ")
  
    'rsD.Open "select * from EncODCProv ",de.cn,
    
    rsBus.Open "select * from EncODCProv where  TIPO = 'A' AND explosion = " & Val(txtExplosion) & " ", de.cn, adOpenKeyset, adLockReadOnly
    
    If rsBus.RecordCount > 0 Then
    rsBus.MoveFirst
    r = 1
    Do While Not rsBus.EOF
   
        With arRepODC
            If rs.State = 1 Then rs.Close
            rs.Open "select * from EncODCProv ", de.cn, adOpenKeyset, adLockReadOnly
            
            .adoDatos.ConnectionString = de.cn.ConnectionString
            .adoDatos.Source = "select e.FolioODC, e.explosion, p.cveProveedor, p.proveedor, CONCAT(p.calle , ', ' , p.colonia , ', ' , p.ciudad) as Domicilio, e.FechaCaptura, e.FechaCancela, e.FechaEntrega, e.Estatus, e.Subtotal, e.IVA, e.Total, e.Observaciones, d.renglon, m.cveMaterial, m.material, d.cantidad, d.pu, d.cantidad * d.pu as importe " & _
                "from EncODCProv e " & _
                "inner join proveedores p on e.proveedor = p.cveProveedor " & _
                "inner join DetODCProv d on e.FolioODC = d.FOLIOODC " & _
                "inner join materiales m on d.material = m.cveMaterial " & _
                "Where e.FolioODC = " & Val(rsBus!Folioodc)
            
            '.lblFecImp = FechaYHoraNormalServidor
            
            .PageSettings.LeftMargin = 600
            .PageSettings.RightMargin = 50
            .PageSettings.TopMargin = 1200
            .PageSettings.BottomMargin = 300
            
            arRepODC.Run
'            arRepODC.Show
            Set oPDF = New ActiveReportsPDFExport.ARExportPDF
            oPDF.FileName = ret & "\" & rsBus!Proveedor & rs!Explosion & " ODC " & rs!Folioodc & ".PDF"
            oPDF.Export arRepODC.Pages
    '       rsproveedores.MoveNext
            arRepODC.Restart
            'arRepODC.Show
        End With
    
      r = r + 1
      rsBus.MoveNext
    Loop
    End If
    
    
    
    '''imprimir
    
'
'    arRepODC.adoDatos.ConnectionString = De.cn.ConnectionString
'     arRepODC.adoDatos.Source = "select e.FolioODC, e.explosion, p.num_prov, p.nom_prov, p.CAL_PROV + ', ' + p.col_prov + ', ' + p.ciu_prov + ', ' + p.pai_prov as Domicilio, e.FechaCaptura, e.FechaCancela, e.FechaEntrega, e.Estatus, e.Subtotal, e.IVA, e.Total, e.Observaciones, d.renglon, m.num_mate, m.des_mate, d.cantidad, d.pu, d.cantidad * d.pu as importe " & _
'                "from EncODCProv e " & _
'                "inner join PROVEEDO p on e.proveedor = p.num_prov " & _
'                "inner join DetODCProv d on e.FolioODC = d.FOLIOODC " & _
'                "inner join material m on d.material = m.NUM_MATE " & _
'                "Where e.FolioODC = " & val(varFolio)
'    arRepODC.Show
'
'
'
'
'
'    MsgBox "Ordenes Generadas Correctamente", vbInformation, "Orden Compra"
'
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"

End Sub



Function Buscar_Carpeta(Optional Titulo As String, Optional Path_Inicial As Variant) As String
  
    On Local Error GoTo errFunction
      
    Dim objShell As Object
    Dim objFolder As Object
    Dim o_Carpeta As Object
      
    ' Nuevo objeto Shell.Application
    Set objShell = CreateObject("Shell.Application")
      
    On Error Resume Next
    'Abre el cuadro de diálogo para seleccionar
    Set objFolder = objShell.BrowseForFolder( _
                            0, _
                            Titulo, _
                            0, _
                            Path_Inicial)
      
    ' Devuelve solo el nombre de carpeta
    Set o_Carpeta = objFolder.Self
      
    ' Devuelve la ruta completa seleccionada en el diálogo
    Buscar_Carpeta = o_Carpeta.Path
    Exit Function
    
'Error
errFunction:
    MsgBox Err.Description, vbCritical
    Buscar_Carpeta = vbNullString
End Function

Private Sub ImprimirPDF()

    On Error GoTo error
    Dim oPDF As ActiveReportsPDFExport.ARExportPDF
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
   ' If txtNumOC = "" Then MsgBox "Indique una orden de compra", vbCritical, "MENSAJE": Exit Sub
  
    Dim ret As String
    ' Le pasa la leyenda del cuadro de iálogo y el path inicial
    ret = Buscar_Carpeta(" ... Seleccione una carpeta ")
  

   
    With arRepODC
        rs.Open "select * from EncODCProv ", de.cn, adOpenKeyset, adLockReadOnly
        
        .adoDatos.ConnectionString = de.cn.ConnectionString
        .adoDatos.Source = "select e.FolioODC, e.Explosion, p.cveProveedor, p.proveedor, CONCAT(p.calle , ', ' , p.colonia , ', ' , p.ciudad)  as Domicilio, e.FechaCaptura, e.FechaCancela, e.FechaEntrega, e.Estatus, e.Subtotal, e.IVA, e.Total, e.Observaciones, d.renglon, m.cveMaterial, m.material, d.cantidad, d.pu, d.cantidad * d.pu as importe " & _
            "from EncODCProv e " & _
            "inner join proveedores p on e.proveedor = p.cveProveedor " & _
            "inner join DetODCProv d on e.FolioODC = d.FOLIOODC " & _
            "inner join materiales m on d.material = m.cveMaterial " & _
            "Where e.FolioODC = " & Val(varFolio)
        
        '.lblFecImp = FechaYHoraNormalServidor
        
        .PageSettings.LeftMargin = 600
        .PageSettings.RightMargin = 50
        .PageSettings.TopMargin = 1200
        .PageSettings.BottomMargin = 300
        
        arRepODC.Run
        arRepODC.Show
        Set oPDF = New ActiveReportsPDFExport.ARExportPDF
        oPDF.FileName = ret & "\" & rs!Proveedor & rs!Explosion & " ODC " & rs!Folioodc & ".PDF"
        oPDF.Export arRepODC.Pages
'        rsproveedores.MoveNext
'        arOrdenCompra.Restart
         arRepODC.Show
    End With

    MsgBox "Ordenes Generadas Correctamente", vbInformation, "Orden Compra"
    
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"

End Sub


Public Sub GeneraExplosionPorProgyProv()

 
    
    On Error GoTo error
    
   
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    Dim rsP As ADODB.Recordset
    Set rsP = New ADODB.Recordset
    
    Dim rsD As ADODB.Recordset
    Set rsD = New ADODB.Recordset
    
    Dim r As Integer
    Dim varCadena As String
    Dim varTrans As Boolean
    Dim varSubTotal As Double
    Dim varTotal As Double
    Dim varIVA As Double
    
       
    
    varTrans = False
    
    ' validaciones
   
    If MsgBox("Confirme que la fecha de entrega es   :   " & dtpFEntrega.Value & ".  ¿Desea continuar ?", vbQuestion + vbYesNo + vbDefaultButton2, "¡¡  C O N F I R M A C I O N   !!") = vbNo Then Exit Sub
    
    If Trim(txtExplosion) = "" Then MsgBox "No ha indicado el número de Explosion", vbExclamation, "MENSAJE":  Exit Sub
    
    de.cn.BeginTrans
    varTrans = True
    
'    If lblIndica = "NUEVO" Then
        rsP.Open "select Proveedor, sum(CantApedir * Costo) as subTotal from ExplosionPorODC where proveedor = '" & varProveedor & "'  group by Proveedor ", de.cn, adOpenKeyset, adLockReadOnly
        varSubTotal = Format(rsP!subTotal, "##0.00")
        varIVA = Format(rsP!subTotal * 0.16, "##0.00")
        varTotal = varSubTotal + varIVA
        
       
        
        rs.Open "select isnull(max(folioodc), 0) + 1 as Folio from encODCProv", de.cn, adOpenKeyset, adLockReadOnly
        varFolio = rs!folio
        ' encabezado
        de.cn.Execute "insert EncODCProv values(" & varFolio & ", " & Val(txtExplosion) & ", '" & varProveedor & "', '" & FechaServidor & "', '" & FechaFormatoSQL(dtpFEntrega.Value) & "', 'A', " & Val(Format(varSubTotal, "#0.00")) & ", " & Val(Format(varIVA, "#0.00")) & ", " & Val(Format(varTotal, "#0.00")) & ", '" & Trim(txtObservaciones) & "', 'A','" & varUsuario & "', '" & FechaYHoraServidor & "', '', '20010101', '', '20010101')"
        
        ' detalle
        If rsD.State = 1 Then rsD.Close
         rsD.Open "select ep.Renglon, ep.Explosion, ep.Proveedor, p.proveedor, ep.Material as cvematerial, m.material,ep.unidad, ep.Pares, ep.Cantidad, " & _
        "ep.Existencia, ep.CantSugeridad, ep.CantApedir, ep.Estatus, ep.costo  from explosionporodc ep " & _
        "inner join proveedores p on  ep.Proveedor = p.cveProveedor " & _
        "inner join materiales m on ep.Material = m.cvematerial where ep.proveedor = '" & varProveedor & "' and explosion = " & Val(txtExplosion) & " ", de.cn, adOpenKeyset, adLockReadOnly


        If rsD.RecordCount > 0 Then
        rsD.MoveFirst
        r = 1
            Do While Not rsD.EOF
               
            If rsD!cantApedir > 0 Then
                de.cn.Execute "insert DetODCProv values(" & varFolio & ", " & r & ", " & rsD!cvematerial & ", " & rsD!cantApedir & ", " & rsD!costo & " )"
            End If
            de.cn.Execute "update ExplosionPorODC set estatus = 'G' where renglon = " & rsD!renglon & " "
            r = r + 1
            rsD.MoveNext
            Loop
        End If
        
        de.cn.Execute "insert OCGeneradasXProgProv values (" & Val(txtExplosion) & ", '" & Trim(varProveedor) & "', " & varFolio & ")"
        
        de.cn.CommitTrans
        varTrans = False
        
        MsgBox "Orden generada con éxito", vbInformation, "Mensaje"
        
     ' End If
    
'    'txtNumOC = rs!Folio
'    MuestraDatos
'    'btnImprimir_Click
'
'    rsNavega.Requery
'    rsNavega.MoveLast
    
    'btnNuevo_Click
    ImprimirPDF
    Exit Sub
    
error:
    If varTrans Then de.cn.RollbackTrans
    MsgBox Err.Description, vbCritical, "Error"
End Sub



Private Sub btnAbrirExp_Click()
    
    varAutorizado = "AUTORIZADO"
    varProceso = "EstatusExplosion"
    frmContraseña.Show 1
    
    If varAutorizado = "NO AUTORIZADO" Then: Exit Sub
    
    If Trim(txtExplosion) = "" Then MsgBox "Favor de indicar la Explosion", vbCritical, "Mensaje": Exit Sub
    If MsgBox("Confirme que desea abrir la explosión   :   " & txtExplosion & ".  ¿Desea continuar ?", vbQuestion + vbYesNo + vbDefaultButton2, "¡¡  C O N F I R M A C I O N   !!") = vbNo Then Exit Sub
        
    ''estatus de la factura a = activa , d = desactivada
    de.cn.Execute "update  ExplosionPorODC  set EstatusExp = 'A' WHERE EXPLOSION = " & Val(txtExplosion) & " "
    MsgBox "Explosión ABIERTA con éxito", vbExclamation, "MENSAJE": Exit Sub
End Sub

Private Sub btnCerrar_Click()
     
    varAutorizado = "NO AUTORIZADO"
    varProceso = "EstatusExplosion"
    frmContraseña.Show 1
    
    If varAutorizado = "NO AUTORIZADO" Then: Exit Sub
     
     If Trim(txtExplosion) = "" Then MsgBox "Favor de indicar la Explosion", vbCritical, "Mensaje": Exit Sub
    If MsgBox("Confirme que desea cerrar la explosión   :   " & txtExplosion & ".  ¿Desea continuar ?", vbQuestion + vbYesNo + vbDefaultButton2, "¡¡  C O N F I R M A C I O N   !!") = vbNo Then Exit Sub
        
    ''estatus de la factura a = activa , d = desactivada
    de.cn.Execute "update  ExplosionPorODC  set EstatusExp = 'D' WHERE EXPLOSION = " & Val(txtExplosion) & " "
    MsgBox "Explosión finalizada con éxito", vbExclamation, "MENSAJE": Exit Sub
End Sub

Private Sub btnGenerar_Click()
     'If Trim(txtExplosion) = "" Then MsgBox "Favor de indicar el Explosion", vbCritical, "Mensaje": Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    Dim r As Double
    Dim varFiltro As String
    
    
    With sprProgramas
    If .MaxRows > 0 Then
        For r = 1 To .MaxRows
            .Row = r
            .Col = 2
            If .Value = 1 Then
                .Col = 1
                If Trim(varFiltro) = "" Then
                    varFiltro = "  programa in(" & Trim(.Text)
                Else
                    varFiltro = varFiltro & ", " & Trim(.Text)
                End If
            End If
        Next
    End If
    End With
    If varFiltro = "" Then
        MsgBox "No se ha indicado un concepto", vbExclamation, "Mensaje": Exit Sub
    End If
    
    'Buscar inventario.Fi12
    sprDetalle.MaxRows = 0
    rs.Open "select  m.cveMaterial, m.material, p.cveproveedor as cveProv, p.proveedor , " & _
    "sum(a.ExistenciaEnProd) as pares, sum( c.consumo * a.ExistenciaEnProd) as cantidad, cast(sum( c.consumo * a.ExistenciaEnProd) as int) as cantSindecimal,sum(c.consumo * a.ExistenciaEnProd) - cast(sum( c.consumo * a.ExistenciaEnProd) as int)   as decimal ," & _
    "ump.unidad,isnull(i.existencia,0) as existencia , M.COSTOA " & _
    "from lotes a " & _
    "inner join detpedidos dp on a.pedido =  dp.pedido " & _
    "inner join consumosxpieza c on c.producto = dp.producto " & _
    "inner join materiales m on c.material = m.cvematerial " & _
    "inner join UnidadesMp ump on m.unidadcpa = ump.cveunidad " & _
    "left join inventariomp i on m.cvematerial = i.material AND almacen = " & Me.txtAlmacen & _
    "inner join deptosprod d on c.departamento = d.cveDepartamento " & _
    "inner join proveedores  p on m.proveedor = p.cveproveedor " & _
    "Where " & varFiltro & ")  and p.cveproveedor not in (select proveedor from OCGeneradasXProgProv where programa = " & Val(txtExplosion) & ")" & _
    "group by  m.cvematerial, m.material, p.cveproveedor, p.proveedor,ump.unidad , i.existencia, COSTOA " & _
    "order by P.cveproveedor, m.material", de.cn, adOpenKeyset, adLockReadOnly
    
    'rs.Open "select  m.num_mate, m.DES_MATE, p.NUM_PROV as cveProv, p.NOM_PROV as proveedor , " & _
    '"sum(a.Existencia) as pares, sum( c.Con_Cons * a.Existencia) as cantida, cast(sum( c.Con_Cons * a.Existencia) as int) as cantSindecimal,sum(c.Con_Cons * a.Existencia) - cast(sum( c.Con_Cons * a.Existencia) as int)   as decimal ," & _
    '"m.UNI_MATE as unidad,i.Fi12_Inve as existencia , M.COSTOA " & _
    '"from programa a " & _
    '"inner join CONSUMOS  c on a.Est_Prog = c.Est_Cons and a.Cor_Prog = c.Cor_Cons and a.Com_Prog = c.Com_Cons " & _
    '"inner join MATERIAL m on c.Mat_Cons = m.NUM_MATE " & _
    '"inner join inventario i on m.num_mate = i.num_inve " & _
    '"inner join deptos  d on c.Dep_Cons = d.Num_Dep " & _
    '"inner join proveedo  p on m.pro_mate = p.num_prov " & _
    '"Where Existencia > 0 And " & varFiltro & ")  and p.num_prov not in (select proveedor from OCGeneradasXProgProv where programa = " & Val(txtExplosion) & ")" & _
    '"group by  m.num_mate, m.DES_MATE, p.NUM_PROV, p.NOM_PROV,m.UNI_MATE , i.Fi12_Inve, COSTOA " & _
    '"order by P.NUM_PROV, m.des_mate", de.cn, adOpenKeyset, adLockReadOnly
        
    If rs.RecordCount > 0 Then
        rs.MoveFirst
        
        r = 1
        With sprDetalle
            .MaxRows = rs.RecordCount
            Do While Not rs.EOF
                .Row = r
                
                .Col = 2: .Text = rs!cveProv
                .Col = 3: .Text = rs!Proveedor
                .Col = 4: .Text = rs!cvematerial
                .Col = 5: .Text = rs!material
                .Col = 6: .Text = rs!unidad
                .Col = 7: .Text = rs!pares
                .Col = 8: .Text = Format(rs!cantidad, "###,###,##0.0000")
                .Col = 9: .Text = Format(rs!Existencia, "###,###,##0.0000")
                 If rs!decimal > 0 Then
                    .Col = 10: .Text = Format(rs!cantSindecimal + 1, "###,###,##0.0000")
                     .Col = 11: .Text = Format(rs!cantSindecimal + 1, "###,###,##0.0000")
                Else
                     .Col = 10: .Text = Format(rs!cantidad, "###,###,##0.0000")
                      .Col = 11: .Text = Format(rs!cantidad, "###,###,##0.0000")
                End If
                
               
                .Col = 12: .Text = Format(rs!costoa, "#,##0.00")
                
                r = r + 1
                rs.MoveNext
            Loop
            btnGuardar.Visible = True
        End With
        
    Else
        MsgBox "No hay información para mostrar", vbCritical, "Mensaje": Exit Sub
    End If
End Sub



Private Sub btnGenerarODC_Click()
    
    On Error GoTo error
    
   btnGuardar_Click
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    Dim rsP As ADODB.Recordset
    Set rsP = New ADODB.Recordset
    
    Dim rsD As ADODB.Recordset
    Set rsD = New ADODB.Recordset
    Dim r As Integer
    Dim varCadena As String
    Dim varTrans As Boolean
    Dim varSubTotal As Double
    Dim varTotal As Double
    Dim varIVA As Double
    Dim varRenglon As Double
    
    If Trim(txtExplosion) = "" Then MsgBox "Favor de indicar el numero de explosión", vbExclamation, "MENSAJE": txtExplosion.SetFocus: Exit Sub
    
    varTrans = False
    
    ' validaciones
   
    If MsgBox("Confirme que la fecha de entrega es   :   " & dtpFEntrega.Value & ".  ¿Desea continuar ?", vbQuestion + vbYesNo + vbDefaultButton2, "¡¡  C O N F I R M A C I O N   !!") = vbNo Then Exit Sub
    
    If Trim(txtExplosion) = "" Then MsgBox "No ha indicado el número de explosión", vbExclamation, "MENSAJE":  Exit Sub
    
    de.cn.BeginTrans
    varTrans = True
    
'    If lblIndica = "NUEVO" Then
     If rsP.State = 1 Then rsP.Close
     rsP.Open "select Proveedor, sum(CantApedir * Costo) as subTotal from ExplosionPorODC where Explosion = " & txtExplosion & " and estatus ='S' group by Proveedor ", de.cn, adOpenKeyset, adLockReadOnly
     
     If rsP.RecordCount > 0 Then
         rsP.MoveFirst
         r = 1
         Do While Not rsP.EOF
             
             varSubTotal = Format(rsP!subTotal, "##0.00")
             varIVA = Format(rsP!subTotal * 0.16, "##0.00")
             varTotal = varSubTotal + varIVA
             
             If rs.State = 1 Then rs.Close
             rs.Open "select isnull(max(folioodc), 0) + 1 as Folio from encODCProv", de.cn, adOpenKeyset, adLockReadOnly
             varFolio = rs!folio
             ' encabezado
             If varTotal > 0 Then
            
              de.cn.Execute "insert EncODCProv values(" & varFolio & ", " & Val(txtExplosion) & ", '" & rsP!Proveedor & "', '" & FechaServidor & "', '" & FechaFormatoSQL(dtpFEntrega.Value) & "', 'A', " & Val(Format(varSubTotal, "#0.00")) & ", " & Val(Format(varIVA, "#0.00")) & ", " & Val(Format(varTotal, "#0.00")) & ", '" & Trim(txtObservaciones) & "', 'A','" & varUsuario & "', '" & FechaYHoraServidor & "', '', '20010101', '', '20010101')"
              
              ' detalle
              If rsD.State = 1 Then rsD.Close
               rsD.Open "select ep.Renglon, ep.Explosion, ep.Proveedor as cveproveedr, p.proveedor, ep.Material as cvematerial, m.material,ep.unidad, ep.Pares, ep.Cantidad, " & _
              "ep.Existencia, ep.CantSugeridad, ep.CantApedir, ep.Estatus, ep.costo  from explosionporodc ep " & _
              "inner join proveedores p on  ep.Proveedor = p.cveproveedor " & _
              "inner join materiales m on ep.Material = m.cvematerial where ep.explosion = " & Val(txtExplosion) & " and ep.proveedor = '" & rsP!Proveedor & "' ", de.cn, adOpenKeyset, adLockReadOnly
              varRenglon = rsD!renglon
             
              If rsD.RecordCount > 0 Then
              rsD.MoveFirst
              r = 1
                  Do While Not rsD.EOF
                     
                  If rsD!cantApedir > 0 Then
                      de.cn.Execute "insert DetODCProv values(" & varFolio & ", " & r & ", " & rsD!cvematerial & ", " & rsD!cantApedir & ", " & rsD!costo & " )"
                  End If
                  de.cn.Execute "update ExplosionPorODC set estatus = 'G' where renglon = " & rsD!renglon & " "
                  r = r + 1
                  rsD.MoveNext
                  Loop
              End If
              
              de.cn.Execute "insert OCGeneradasXProgProv values (" & Val(txtExplosion) & ", '" & Trim(varProveedor) & "', " & varFolio & ")"
            End If
           r = r + 1
          rsP.MoveNext
        Loop
    Else
        MsgBox "No hay ordenes para generar", vbExclamation, "MENSAJE": txtExplosion.SetFocus: de.cn.RollbackTrans: Exit Sub
    
    End If
     
     de.cn.CommitTrans
     varTrans = False
     
     MsgBox "Orden generada con éxito", vbInformation, "Mensaje"
     
     
    ImprimirPDFTodos
    btnImprimirODC_Click
    btnMostrar_Click
    
    
    Exit Sub
    
error:
    If varTrans Then de.cn.RollbackTrans
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnGuardar_Click()
    
    
    
    'If Trim(txtExplosion) = "" Then MsgBox "Favor de indicar el numero de Explosion", vbExclamation: txtExplosion.SetFocus: Exit Sub
    If sprDetalle.MaxRows = 0 Then MsgBox "No hay ningun dato por guardar", vbExclamation: Exit Sub
    
    On Error GoTo error
    Dim r As Double
    Dim varCadena As String
    Dim varTrans As Boolean
    Dim varRenglon As Double
    Dim varExistencia As Double
    Dim varCantSug As Double
    Dim varCantPedir As Double
    Dim varCosto As Double
    Dim varExplosion As Double
    Dim varFiltro As String
     
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    Dim rsPro As ADODB.Recordset
    Set rsPro = New ADODB.Recordset
    
    Dim rsExplosion As ADODB.Recordset
    Set rsExplosion = New ADODB.Recordset
    
    
    
    ''' seleciono los programas para guardar el numero de explosion
    If btnMostrar.Visible = False Then
    If btnGenerar.Visible = True Then
        With sprProgramas
        If .MaxRows > 0 Then
            For r = 1 To .MaxRows
                .Row = r
                .Col = 2
                If .Value = 1 Then
                    .Col = 1
                    If Trim(varFiltro) = "" Then
                        varFiltro = "  programa in(" & Trim(.Text)
                    Else
                        varFiltro = varFiltro & ", " & Trim(.Text)
                    End If
                End If
            Next
        End If
        End With
        If varFiltro = "" Then
            MsgBox "No se ha indicado un programa", vbExclamation, "Mensaje": Exit Sub
        End If
    End If
    End If
    ''
    '' busco el siguiente folio de la explosion
    
    rsExplosion.Open "select isnull(max(Explosion) + 1 ,0)  as NumExplo from lotes ", de.cn, adOpenKeyset, adLockReadOnly
    varExplosion = rsExplosion!numexplo
    rsExplosion.Close
    '''
    varTrans = False
    
    de.cn.BeginTrans
    varTrans = True
    
    rsPro.Open "select * from explosionporodc where explosion = " & Val(txtExplosion) & " ", de.cn, adOpenKeyset, adLockReadOnly
    If rsPro.RecordCount > 0 Then
        With sprDetalle
            For r = 1 To .MaxRows
                .Row = r
                
                If rs.State = 1 Then rs.Close
                rs.Open "select isnull(max(renglon),0) + 1 as renglon from explosionporodc", de.cn, adOpenKeyset, adLockReadOnly
                
                varCadena = rs!renglon & ", " & Val(txtExplosion) & ""
                
                .Col = 1: varRenglon = Val(.Text)
               
                .Col = 9: varExistencia = Val(Format(.Text, "#0.0000"))      ' existencia
                .Col = 10: varCantSug = Val(Format(.Text, "#0.0000"))     ' cantSugeridad
                .Col = 11: varCantPedir = Val(Format(.Text, "#0.0000"))    ' cantAPedir
                .Col = 12: varCosto = Val(Format(.Text, "#0.00"))
                de.cn.Execute "update ExplosionPorODC set existencia = " & varExistencia & ", cantsugeridad = " & varCantSug & ", cantapedir = " & varCantPedir & ", costo = " & varCosto & "  where renglon = " & varRenglon & " "
            Next
        End With
    Else
        With sprDetalle
                For r = 1 To .MaxRows
                    .Row = r
                    
                    If rs.State = 1 Then rs.Close
                    rs.Open "select isnull(max(renglon),0) + 1 as renglon from explosionporodc", de.cn, adOpenKeyset, adLockReadOnly
                    
                    varCadena = rs!renglon & ", " & varExplosion & " "
                    
                    .Col = 2: varCadena = varCadena & ", '" & Trim(.Text) ' proveedor
                    .Col = 4: varCadena = varCadena & "', " & Val(Format(.Text))     ' material
                   
                    .Col = 6: varCadena = varCadena & ", '" & Trim(.Text) ' unidad
                    .Col = 7: varCadena = varCadena & "', " & Val(.Text)    ' pares
                    .Col = 8: varCadena = varCadena & ", " & Val(Format(.Text, "#0.0000"))   ' cantidad
                    .Col = 9: varCadena = varCadena & ", " & Val(Format(.Text, "#0.0000"))     ' existencia
                    .Col = 10: varCadena = varCadena & ", " & Val(Format(.Text, "#0.0000"))     ' cantSugeridad
                    .Col = 11: varCadena = varCadena & ", " & Val(Format(.Text, "#0.0000"))   ' cantAPedir
                    .Col = 12: varCadena = varCadena & ", " & Val(Format(.Text, "#0.00"))   ' costo
                    
                    de.cn.Execute "insert ExplosionPorODC values(" & varCadena & ",'S','A')"
                   
                Next
            End With
             txtExplosion = varExplosion
            sprProgramas.Enabled = False
            de.cn.Execute "update lotes set explosion =  " & varExplosion & " where " & varFiltro & ") "
             btnMostrar_Click
    End If
    de.cn.CommitTrans
    varTrans = False
    btnGenerarODC.Visible = True
    btnImprimirODC.Visible = True
    btnImReporte.Visible = True
    
    
    
    
    
    
    MsgBox "Datos guardados con éxito", vbInformation, "Mensaje"
    txtExplosion.SetFocus
    btnGenerar.Visible = False
    btnMostrar.Visible = True
 Exit Sub
error:
    If varTrans Then de.cn.RollbackTrans
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnImprimirODC_Click()
    On Error GoTo error
    If Trim(txtExplosion) = "" Then MsgBox "Favor de indicar el numero de explosión", vbExclamation, "MENSAJE": txtExplosion.SetFocus: Exit Sub
    With arRepODC
        arRepODC.adoDatos.ConnectionString = de.cn.ConnectionString
        'arOrdenCompra.adoDatos.Source = "select * from vwimpordencompra where programa=" & txtProg & " order by programa,nom_prov,DMAT_ALM"
        
        'arRepODC.adoDatos.Source = "select * from vwimpordencompra  where año= " & txtaño & " and programa= " & txtProg & " and especial=" & txtEsp & " and totalpedida<>0 order by programa,nom_prov,DMAT_ALM"
        
        
          arRepODC.adoDatos.Source = "select E.TIPO, e.FolioODC, e.explosion, p.cveproveedor, p.proveedor, CONCAT(p.calle , ', ' , p.colonia , ', ' , p.ciudad) as Domicilio, e.FechaCaptura, e.FechaCancela, e.FechaEntrega, e.Estatus, e.Subtotal, e.IVA, e.Total, e.Observaciones, d.renglon, m.cvematerial, m.material, d.cantidad, d.pu, d.cantidad * d.pu as importe " & _
                    "from EncODCProv e " & _
                    "inner join proveedores p on e.proveedor = p.cveproveedor " & _
                    "inner join DetODCProv d on e.FolioODC = d.FOLIOODC " & _
                    "inner join materiales m on d.material = m.cvematerial " & _
                    "Where E.TIPO = 'A' AND e.explosion = " & Val(txtExplosion)
        
        
        .PageSettings.LeftMargin = 600
        .PageSettings.RightMargin = 50
        .PageSettings.TopMargin = 1200
        .PageSettings.BottomMargin = 300
        
        
        arRepODC.Show
        
    End With
    Exit Sub
    
    
error:
    MsgBox Err.Description, vbCritical
End Sub

Private Sub btnImReporte_Click()
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
     Dim rsE As ADODB.Recordset
    Set rsE = New ADODB.Recordset
    Dim r As Double
    
    de.cn.Execute "delete  ReporteExpODC"
    
    If rs.State = 1 Then rs.Close
'    rs.Open "SELECT  eo.FolioODC, e.Programa , e.Proveedor, e.Material, e.Cantidad, e.Existencia, e.CantSugeridad, e.CantApedir " & _
'    "FROM dbo.EncODCProv AS eo " & _
'    "LEFT OUTER JOIN dbo.ExplosionPorODC AS e ON eo.Proveedor = e.Proveedor AND eo.Programa = eo.Programa " & _
'    "WHERE (e.Programa = " & val(txtExplosion) & ")", De.cn, adOpenKeyset, adLockReadOnly

   
   rs.Open "SELECT  ISNULL(eo.FolioODC,'') AS FOLIOODC, e.explosion , e.Proveedor, e.Material, e.Cantidad, e.Existencia, e.CantSugeridad, e.CantApedir " & _
    "FROM dbo.ExplosionPorODC  AS e " & _
    "LEFT OUTER JOIN dbo.EncODCProv AS eO ON  e.Proveedor = eo.Proveedor and e.explosion = eo.explosion  " & _
    "AND eo.explosion = eo.explosion WHERE (e.explosion = " & Val(txtExplosion) & ") ", de.cn, adOpenKeyset, adLockReadOnly

   
    If rs.RecordCount > 0 Then
    rs.MoveFirst
    r = 1
        Do While Not rs.EOF
        If rsE.State = 1 Then rsE.Close
        rsE.Open "select proveedor, SUM(de.cantidad) as dcan_entr from enckardexmp  ee inner join detkardexmp de on ee.FolioKardexMP = de.FolioKardexMP INNER JOIN conceptosmovmp cmp ON ee.concepto = cmp.cveconcepto Where cmp.efecto = 'E' AND OC <> 0 AND OC = " & rs!Folioodc & " And de.material = " & rs!material & "  group by   ee.proveedor", de.cn, adOpenKeyset, adLockReadOnly
        If rsE.RecordCount > 0 Then
            de.cn.Execute "Insert Into reporteExpODC values(" & rs!Folioodc & ", " & Val(txtExplosion) & ", '" & rs!Proveedor & "', " & rs!material & ", " & rs!cantidad & ", " & rs!Existencia & ", " & rs!cantsugeridad & ", " & rs!cantApedir & ", '','" & rsE!Pro_Entr & "', " & rsE!dcan_entr & "  )"
        Else
            de.cn.Execute "Insert Into reporteExpODC values(" & rs!Folioodc & ", " & Val(txtExplosion) & ", '" & rs!Proveedor & "', " & rs!material & ", " & rs!cantidad & ", " & rs!Existencia & ", " & rs!cantsugeridad & ", " & rs!cantApedir & ", '','', 0 )"
        End If
        r = r + 1
        rs.MoveNext
        Loop
    End If
    
    
      With arRepExpODC
        .adoDatos.ConnectionString = de.cn.ConnectionString
        .adoDatos.Source = " select folioodc, explosion, ProveedorODC, p.proveedor, m.cvematerial as cvemate, m.material, Cantidad, " & _
        "Existencia , cantsug, cantaped, CantSurtida ,  cantaped - CantSurtida as Total " & _
        "from ReporteExpODC  odc " & _
        "inner join materiales m on  odc.Material = m.cvematerial " & _
        "inner join proveedores p on odc.ProveedorODC = p.cveproveedor " & _
        "order by  cveProveedor"
        
        '.lblFecImp = FechaYHoraNormalServidor
         .lblFecha = FechaYHoraNormalServidor
         Dim varCantPed As Double
         Dim varCantSur As Double
'
'         varCantPed = Format(.adoDatos.Recordset!cantaped, "###,###,##0.0000")
'         varCantSur = Format(.adoDatos.Recordset!cantsurtida, "###,###,##0.0000")
''
'         If varCantPed < varCantSur Then
'            .Field32 = varCantPed - varCantSur
'         Else
'            .Field32 = varCantSur - varCantPed
'         End If
'
         
        .PageSettings.LeftMargin = 655
        .PageSettings.RightMargin = 10
        .PageSettings.TopMargin = 1000
        .PageSettings.BottomMargin = 300
        
        .Label27 = "EXPLOSION DE MATERIALES NO." & txtExplosion & ""
        
        .Show
    End With

    Exit Sub
    
    
End Sub

Private Sub btnMostrar_Click()
    If Trim(txtExplosion) = "" Then MsgBox "Favor de indicar la explosión", vbCritical, "Mensaje": Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    Dim r As Double
    
    sprDetalle.MaxRows = 0
    
    rs.Open "select ep.Renglon, ep.explosion, ep.Proveedor as cveproveedor, p.proveedor, ep.Material as cvematerial, m.material,ep.unidad, ep.Pares, ep.Cantidad, " & _
    "ep.Existencia, ep.CantSugeridad, ep.CantApedir, ep.Estatus, costo  from explosionporodc ep " & _
    "inner join proveedores p on  ep.Proveedor = p.cveproveedor " & _
    "inner join materiales m on ep.Material = m.cvematerial where  ep.estatus <> 'G' AND explosion = " & Val(txtExplosion) & " ", de.cn, adOpenKeyset, adLockReadOnly
        
    If rs.RecordCount > 0 Then
        rs.MoveFirst
        
        r = 1
        With sprDetalle
            .MaxRows = rs.RecordCount
            Do While Not rs.EOF
                .Row = r
                
                .Col = 1: .Text = rs!renglon
                .Col = 2: .Text = rs!cveproveedor
                .Col = 3: .Text = rs!Proveedor
                .Col = 4: .Text = rs!material
                .Col = 5: .Text = rs!cvematerial
                .Col = 6: .Text = rs!material
                .Col = 7: .Text = rs!pares
                If Format(rs!cantidad, "###,###,##0.0000") = 0 Then
                .Col = 8: .Text = ""
                Else
                .Col = 8: .Text = Format(rs!cantidad, "###,###,##0.0000")
                End If
                If Format(rs!Existencia, "###,###,##0.0000") = 0 Then
                    .Col = 9: .Text = ""
                Else
                .Col = 9: .Text = Format(rs!Existencia, "###,###,##0.0000")
                End If
                If Format(rs!cantsugeridad, "###,###,##0.0000") = 0 Then
                    .Col = 10: .Text = ""
                Else
                .Col = 10: .Text = Format(rs!cantsugeridad, "###,###,##0.0000")
                End If
                If Format(rs!cantApedir, "###,###,##0.0000") = 0 Then
                    .Col = 11: .Text = ""
                Else
                    .Col = 11: .Text = Format(rs!cantApedir, "###,###,##0.0000")
                End If
                If Format(rs!costo, "#,##0.00") = 0 Then
                    .Col = 12: .Text = 0
                Else
                    .Col = 12: .Text = Format(rs!costo, "#,##0.00")
                End If
                r = r + 1
                rs.MoveNext
            Loop
        End With
        OrdenesGeneradas
        ConsultarPrograma
        btnGenerarODC.Visible = True
        btnImprimirODC.Visible = True
        btnImReporte.Visible = True
        btnCerrar.Visible = True
        btnAbrirExp.Visible = True
        lblEstatus.Visible = False
        btnGuardar.Visible = True
        
    Else
        OrdenesGeneradas
        ConsultarPrograma
        If rs.State = 1 Then rs.Close
        rs.Open "select * from explosionporodc where explosion = " & Val(txtExplosion) & " ", de.cn, adOpenKeyset, adLockReadOnly
        If rs.RecordCount > 0 Then
            btnGenerarODC.Visible = True
            btnImprimirODC.Visible = True
            btnImReporte.Visible = True
            btnCerrar.Visible = True
            btnAbrirExp.Visible = True
            lblEstatus.Visible = True
        Else
            MsgBox "No hay información para mostrar", vbCritical, "Mensaje": Exit Sub
        End If
    End If
   
End Sub

Private Sub btnNinguno_Click()
    Dim r As Double
    
    With sprProgramas
        If .MaxRows > 0 Then
            For r = 1 To .MaxRows
                .Row = r
                .Col = 2: .Value = 0
            Next
        End If
    End With
    sprDetalle.MaxRows = 0
End Sub

Private Sub btnTodas_Click()
     Dim r As Double
    
    With sprProgramas
        If .MaxRows > 0 Then
            For r = 1 To .MaxRows
                .Row = r
                .Col = 2: .Value = 1
            Next
        End If
    End With
    sprDetalle.MaxRows = 0
End Sub

Private Sub Form_Load()
    dtpFEntrega = Date + 15
    MuestraProgramas
    btnNinguno_Click
End Sub



Private Sub sprDetalle_Change(ByVal Col As Long, ByVal Row As Long)
        Dim existenciaDesc As Double
        Dim existenciaSdesc As Double
    If Col = 9 Then
        Dim Existencia As Double
        Dim varCantPedir As Double
        sprDetalle.Row = Row
        
        sprDetalle.Col = 9
        If sprDetalle.Text <> "" Then Existencia = CDbl(sprDetalle.Text)
        sprDetalle.Col = 8
        If sprDetalle.Text <> "" Then varCantPedir = CDbl(sprDetalle.Text)
        sprDetalle.Col = 10
        If Existencia >= varCantPedir Then
            sprDetalle.Text = 0
        Else
             existenciaDesc = varCantPedir - Existencia
             existenciaDesc = (varCantPedir - Existencia) - Fix(existenciaDesc)
             
             If existenciaDesc > 0 Then
             sprDetalle.Text = Format(Fix(varCantPedir - Existencia) + 1, "###,###,##0.0000")
             Else
                sprDetalle.Text = Format(varCantPedir - Existencia, "###,###,##0.0000")
             End If
        End If
        
        sprDetalle.Col = 11
        If Existencia >= varCantPedir Then
            sprDetalle.Text = 0
        Else
             existenciaDesc = varCantPedir - Existencia
             existenciaDesc = (varCantPedir - Existencia) - Fix(existenciaDesc)
             'sprDetalle.Text = Format(varCantPedir - Existencia, "###,###,##0.0000")
             If existenciaDesc > 0 Then
             sprDetalle.Text = Format(Fix(varCantPedir - Existencia) + 1, "###,###,##0.0000")
             Else
                sprDetalle.Text = Format(varCantPedir - Existencia, "###,###,##0.0000")
             End If
        End If
        sprDetalle.Col = Col
    End If
End Sub

Private Sub sprDetalle_Click(ByVal Col As Long, ByVal Row As Long)

    varProveedor = ""
    With sprDetalle
        If Col = .MaxCols Then
               .Row = Row
               If btnMostrar.Visible = False Then MsgBox "Favor de guardar la explosión": Exit Sub
               .Col = 2: varProveedor = Trim(.Text)
               GeneraExplosionPorProgyProv
               btnMostrar_Click
        End If
        
        If Col = 2 Then
            .Row = .Row
             .Col = 2: varProveedor = Trim(.Text)
             
            sprDetalle_KeyPress True
        End If
    End With
    
End Sub


Private Sub sprDetalle_KeyPress(KeyAscii As Integer)
    
   ' varProveedor2 = ""
    If KeyAscii = 13 Then
     If sprDetalle.ActiveCol = 2 Then
    
     sprDetalle.Col = sprDetalle.ActiveCol
         sprDetalle.Row = sprDetalle.ActiveRow
         
         With sprDetalle
             If .Text = "" Then
                 varAyudaCatalogo = "Proveedores"
                 frmAyudaCatalogos.Show 1
                 .Col = 2: .Text = varcveAyuda
             End If
             '.Col = 2: .Text = varProveedor2
             
             sprDetalle_Validate True
         
         End With
     End If
    End If
End Sub

Private Sub sprDetalle_LeaveCell(ByVal Col As Long, ByVal Row As Long, ByVal NewCol As Long, ByVal NewRow As Long, Cancel As Boolean)
'     sprDetalle.Col = Col
'
'    sprDetalle.Col = 2
'    sprDetalle.FontSize = 14
'    sprDetalle.FontBold = False
End Sub

Private Sub sprDetalle_Validate(Cancel As Boolean)
     'If Trim() = "" Then Exit Sub
    
    
End Sub

Private Sub sprODCGen_Click(ByVal Col As Long, ByVal Row As Long)
    With sprODCGen
    If Col = .MaxCols Then
           .Row = Row
           .Col = 1
           frmOrdenesDECompras.Show
           frmOrdenesDECompras.txtNumOC = Val(.Text)
           frmOrdenesDECompras.MuestraDatos
    End If
    End With
End Sub

Private Sub sprProgramas_Click(ByVal Col As Long, ByVal Row As Long)
    With sprProgramas
        If Col = .MaxCols Then
            .Row = Row
            
             If .Value = 1 Or .Value = 0 Then
                 sprDetalle.MaxRows = 0
             End If
        End If
    End With
End Sub



Private Sub txtAlmacen_KeyPress(KeyAscii As Integer)
    On Error GoTo error
        If KeyAscii <> 13 Then ValidaSoloEntero (KeyAscii): Exit Sub
        If Me.txtAlmacen = "" Then
            varAyudaCatalogo = "AlmacenesMP"
            varDescAyuda = ""
            frmAyudaCatalogos.Show 1
            Me.txtAlmacen = varcveAyuda
            Me.lblAlmacen = varDescAyuda
            Me.txtExplosion.SetFocus
        End If
        txtAlmacen_Validate True
    Exit Sub
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtAlmacen_Validate(Cancel As Boolean)
On Error GoTo error
    If Trim(txtAlmacen) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select * from almacenes where cvealmacen = '" & Trim(txtAlmacen) & "'", de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtAlmacen = rs!cvealmacen
        lblAlmacen = rs!almacen
        Me.txtExplosion.SetFocus
    Else
        MsgBox "No existe cliente con esta clave", vbCritical, "Mensaje"
        txtAlmacen = ""
    End If
    Exit Sub
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtExplosion_Change()
    
    sprDetalle.MaxRows = 0
    sprODCGen.MaxRows = 0
    btnMostrar.Visible = False
    btnGenerar.Visible = False
    btnImprimirODC.Visible = False
    btnImReporte.Visible = False
    btnGenerarODC.Visible = False
    btnAbrirExp.Visible = False
    btnCerrar.Visible = False
    btnGuardar.Visible = False
    sprProgramas.MaxRows = 0
    lblEstatus.Visible = False
    MuestraProgramas
    sprProgramas.Enabled = True
    btnGenerar.Visible = True
    
    
End Sub

Private Sub txtExplosion_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        If Trim(txtExplosion) <> "" Then
            txtExplosion_Validate True
        End If
        'btnGenerar.SetFocus
    End If
End Sub

Private Sub txtExplosion_LostFocus()
    txtExplosion_Validate True
End Sub

Private Sub txtExplosion_Validate(Cancel As Boolean)
    If Trim(txtExplosion) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select * from explosionporodc where explosion = '" & Val(txtExplosion) & "'", de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        btnMostrar.Visible = True
        btnGenerar.Visible = False
        sprProgramas.Enabled = False
        
    Else
'        btnGenerar.Visible = True
'        btnMostrar.Visible = False
'        btnGenerarODC.Visible = False
'        btnImprimirODC.Visible = False
'        btnImReporte.Visible = False
         btnGenerar.Visible = True
    MsgBox "Numero de explosión no valido0", vbExclamation, "MENSAJE": Exit Sub
        
    End If
End Sub


