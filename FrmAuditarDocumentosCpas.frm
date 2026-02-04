VERSION 5.00
Object = "{F856EC8B-F03C-4515-BDC6-64CBD617566A}#8.0#0"; "fpSPR80.OCX"
Begin VB.Form FrmAuditarDocumentosCpas 
   BackColor       =   &H00BF6624&
   Caption         =   "Recepción de paquetes de documentos"
   ClientHeight    =   9270
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   15960
   LinkTopic       =   "Form1"
   ScaleHeight     =   9270
   ScaleWidth      =   15960
   StartUpPosition =   3  'Windows Default
   Begin FPSpreadADO.fpSpread sprDet 
      Height          =   7905
      Left            =   270
      TabIndex        =   0
      Top             =   885
      Width           =   6615
      _Version        =   524288
      _ExtentX        =   11668
      _ExtentY        =   13944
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
      SpreadDesigner  =   "FrmAuditarDocumentosCpas.frx":0000
   End
   Begin FPSpreadADO.fpSpread sprDetalle 
      Height          =   7260
      Left            =   7110
      TabIndex        =   1
      Top             =   885
      Width           =   8565
      _Version        =   524288
      _ExtentX        =   15108
      _ExtentY        =   12806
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
      SpreadDesigner  =   "FrmAuditarDocumentosCpas.frx":0593
   End
   Begin VB.Label Label3 
      Alignment       =   1  'Right Justify
      BackColor       =   &H008E0EED&
      BackStyle       =   0  'Transparent
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   495
      Left            =   13200
      TabIndex        =   4
      Top             =   8175
      Width           =   1935
   End
   Begin VB.Label Label2 
      BackColor       =   &H00FFFFFF&
      BackStyle       =   0  'Transparent
      Caption         =   "IMPORTE FINAL"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   18
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Index           =   0
      Left            =   9960
      TabIndex        =   3
      Top             =   8175
      Width           =   3135
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      BackColor       =   &H00BF6624&
      Caption         =   "PAQUETES POR RECIBIR"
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
      Height          =   585
      Left            =   0
      TabIndex        =   2
      Top             =   0
      Width           =   15615
   End
End
Attribute VB_Name = "FrmAuditarDocumentosCpas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
''Option Explicit
''
''Private Sub ImporteFinal()
''    Dim varSubImporte As Double
''    Dim varImporteFinal As Double
''    Dim r As Double
''
''    With sprDetalle
''        For r = 1 To .MaxRows
''            .Row = r
''
''            .Col = 5: varSubImporte = Val(.Text)
''
''            varImporteFinal = varSubImporte + varImporteFinal
''
''        Next
''    End With
''     'lblImporteFinal = varImporteFinal
''     'Text1 = varImporteFinal
''     Label3 = Format(varImporteFinal, "###,###,##0.00")
''End Sub
''
''
''
''Private Sub MostrarDatos()
''    Dim rs As ADODB.Recordset
''    Set rs = New ADODB.Recordset
''    Dim r As Double
''    Dim varFiltro As String
'''
'''    If optFacturas Then varFiltro = "A"
'''    If optRemisiones Then varFiltro = "B"
'''
'''
''    rs.Open "select paquete, FechaPaquete from enckardexMP E  " & _
''    "inner join proveedores p  on e.proveedor = p.cveProveedor where   estReferencia = 'A'  and paquete > 0 group by Paquete , FechaPaquete ", de.cn, adOpenKeyset, adLockReadOnly
''
''
''     If rs.RecordCount > 0 Then
''        rs.MoveFirst
''        r = 1
''        With sprDet
''            .MaxRows = rs.RecordCount
''            Do While Not rs.EOF
''                .Row = r
''                .Col = 2: .Text = rs!Paquete
'''                If rs!tip_entr = "A" Then
'''                    .Col = 3: .Text = "FACTURA"
'''                Else
'''                    .Col = 3: .Text = "REMISION"
'''                End If
''
''                .Col = 3: .Text = rs!FechaPaquete
''
''
''
''                r = r + 1
''                rs.MoveNext
''            Loop
''        End With
''    Else
''        MsgBox "No hay documentos para generar paquetes", vbCritical, "Mensaje": sprDet.MaxRows = 0: sprDetalle.MaxRows = 0: Exit Sub
''    End If
''    rs.Close
''
''End Sub
''
''
''Private Sub Form_Load()
''    MostrarDatos
''End Sub
''
''Private Sub optFacturas_Click()
''    MostrarDatos
''    sprDetalle.MaxRows = 0
''End Sub
''
''Private Sub optRemisiones_Click()
''    MostrarDatos
''    sprDetalle.MaxRows = 0
''End Sub
''
''
''
''Private Sub sprDet_Click(ByVal Col As Long, ByVal Row As Long)
''     Dim varPaquete As Double
''    Dim rs As ADODB.Recordset
''    Dim r As Double
''    Set rs = New ADODB.Recordset
''
''    With sprDet
''
''        If Col = .MaxCols Then
''            .Row = Row
''            .Col = 2: varPaquete = Trim(.Text)
''    '               GeneraExplosionPorProgyProv
''    '               btnMostrar_Click
''
''            rs.Open " select * from enckardexMP e " & _
''            "inner join proveedores p  on e.proveedor = p.cveproveedor  where paquete = " & varPaquete & _
''            " ORDER BY p.proveedor, referencia", de.cn, adOpenKeyset, adLockReadOnly
''
''
''            If rs.RecordCount > 0 Then
''                rs.MoveFirst
''                r = 1
''                With sprDetalle
''                .MaxRows = rs.RecordCount
''                Do While Not rs.EOF
''                    .Row = r
''                    .Col = 1: .Text = rs!foliokardexmp
''                    .Col = 2: .Text = rs!referencia
''                    .Col = 3: .Text = rs!Proveedor
''                    .Col = 4: .Text = rs!tipo
''                    .Col = 5: .Text = Format(rs!Total, "#0.00")
''                    r = r + 1
''                    rs.MoveNext
''                Loop
''                End With
''           End If
''           ImporteFinal
''        End If
''
''        If Col = 1 Then
''            .Row = Row
''            varAutorizado = "NO AUTORIZADO"
''            varProceso = "RECIBIR PAQUETE"
''            frmContraseña.Show 1
''            FrmRecibirPaquete.Show
''            If varAutorizado = "NO AUTORIZADO" Then: Exit Sub
''
''
''            .Col = 2: varPaquete = Trim(.Text)
''
''            If MsgBox("Está seguro que desea aplicar el paquete numero " & varPaquete & "?", vbQuestion + vbYesNo + vbDefaultButton2, "C O N F I R M A C I O N") = vbNo Then Exit Sub
''
''            de.cn.Execute "update  enckardexMP set estReferencia = 'S' ,  UsuarioRecPaq = '" & varUsuario & "', FechaRecPaq = '" & FechaYHoraServidor & "'  where paquete = " & varPaquete & " "
''            MsgBox "El paquete ha sido aplicado exitosamente", vbInformation, "MENSAJE"
''
''            MostrarDatos
''
''        End If
''    End With
''End Sub
''
