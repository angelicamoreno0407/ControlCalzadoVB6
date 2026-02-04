VERSION 5.00
Object = "{F856EC8B-F03C-4515-BDC6-64CBD617566A}#8.0#0"; "fpSPR80.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmPaquetesDocumentosCpas 
   BackColor       =   &H00BF6624&
   Caption         =   "Paquetes"
   ClientHeight    =   13215
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   18540
   LinkTopic       =   "Form1"
   ScaleHeight     =   13215
   ScaleWidth      =   18540
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame2 
      BackColor       =   &H00BF6624&
      Caption         =   "Consultar Paquete existente"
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
      Height          =   1665
      Left            =   150
      TabIndex        =   14
      Top             =   1275
      Width           =   13815
      Begin VB.CommandButton btnBuscar 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Buscar"
         CausesValidation=   0   'False
         Height          =   750
         Left            =   3900
         Picture         =   "frmPaquetesDocumentosCpas.frx":0000
         Style           =   1  'Graphical
         TabIndex        =   18
         Top             =   450
         Width           =   800
      End
      Begin VB.TextBox txtPaquete 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   495
         Left            =   1740
         TabIndex        =   16
         Top             =   525
         Width           =   1935
      End
      Begin VB.CommandButton btnImpPaquete 
         Height          =   1170
         Left            =   7050
         Picture         =   "frmPaquetesDocumentosCpas.frx":045D
         Style           =   1  'Graphical
         TabIndex        =   15
         Top             =   300
         Width           =   1245
      End
      Begin VB.Label Label5 
         BackStyle       =   0  'Transparent
         Caption         =   "Paquete"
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
         Height          =   375
         Left            =   300
         TabIndex        =   17
         Top             =   645
         Width           =   1455
      End
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00BF6624&
      Caption         =   "Generar Paquete Nuevo"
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
      Height          =   1815
      Left            =   150
      TabIndex        =   5
      Top             =   3075
      Width           =   13815
      Begin VB.CommandButton btnPaquete 
         Caption         =   "Generar Paquete"
         DownPicture     =   "frmPaquetesDocumentosCpas.frx":112D
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1350
         Left            =   9300
         Picture         =   "frmPaquetesDocumentosCpas.frx":1DD9
         Style           =   1  'Graphical
         TabIndex        =   13
         Top             =   375
         Width           =   1590
      End
      Begin VB.OptionButton optFacturas 
         BackColor       =   &H00BF6624&
         Caption         =   "Solo A"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   495
         Left            =   1785
         TabIndex        =   11
         Top             =   300
         Width           =   1935
      End
      Begin VB.OptionButton optRemisiones 
         BackColor       =   &H00BF6624&
         Caption         =   "Solo B"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   495
         Left            =   4185
         TabIndex        =   10
         Top             =   300
         Width           =   2295
      End
      Begin VB.OptionButton optTodosT 
         BackColor       =   &H00BF6624&
         Caption         =   "Todos "
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   495
         Left            =   225
         TabIndex        =   9
         Top             =   300
         Value           =   -1  'True
         Width           =   1335
      End
      Begin VB.CommandButton Command1 
         BackColor       =   &H007A59D2&
         Caption         =   "Buscar Documentos"
         DownPicture     =   "frmPaquetesDocumentosCpas.frx":2A85
         Height          =   495
         Left            =   5475
         Style           =   1  'Graphical
         TabIndex        =   6
         Top             =   1050
         Width           =   1725
      End
      Begin MSComCtl2.DTPicker dtpAl 
         Height          =   375
         Left            =   810
         TabIndex        =   7
         Top             =   1125
         Width           =   1995
         _ExtentX        =   3519
         _ExtentY        =   661
         _Version        =   393216
         Format          =   66977793
         CurrentDate     =   43942
      End
      Begin MSComCtl2.DTPicker dtpDel 
         Height          =   375
         Left            =   825
         TabIndex        =   8
         Top             =   1125
         Width           =   1935
         _ExtentX        =   3413
         _ExtentY        =   661
         _Version        =   393216
         Format          =   66977793
         CurrentDate     =   43942
      End
      Begin VB.Label Label3 
         BackStyle       =   0  'Transparent
         Caption         =   "Al"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   375
         Left            =   210
         TabIndex        =   12
         Top             =   1125
         Width           =   495
      End
   End
   Begin VB.CommandButton btnNuevo 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Nuevo Paquete"
      Height          =   1125
      Left            =   75
      Picture         =   "frmPaquetesDocumentosCpas.frx":32A1
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   75
      Width           =   1110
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
      Left            =   16215
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   5820
      Width           =   1080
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
      Left            =   16215
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   5250
      Width           =   1080
   End
   Begin FPSpreadADO.fpSpread sprDetalle 
      Height          =   7950
      Left            =   120
      TabIndex        =   0
      Top             =   4950
      Width           =   15915
      _Version        =   524288
      _ExtentX        =   28072
      _ExtentY        =   14023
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
      MaxCols         =   8
      MaxRows         =   1
      SpreadDesigner  =   "frmPaquetesDocumentosCpas.frx":3B6B
   End
   Begin VB.Label lbltotAB 
      Alignment       =   1  'Right Justify
      BorderStyle     =   1  'Fixed Single
      Caption         =   "0.00"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   390
      Left            =   16275
      TabIndex        =   23
      Top             =   8700
      Width           =   1965
   End
   Begin VB.Line Line2 
      BorderColor     =   &H80000000&
      X1              =   16125
      X2              =   18375
      Y1              =   8475
      Y2              =   8475
   End
   Begin VB.Line Line1 
      X1              =   16125
      X2              =   18375
      Y1              =   8400
      Y2              =   8400
   End
   Begin VB.Label Label8 
      BackStyle       =   0  'Transparent
      Caption         =   "Total B:"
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
      Height          =   375
      Left            =   16275
      TabIndex        =   22
      Top             =   7500
      Width           =   1980
   End
   Begin VB.Label lblTotB 
      Alignment       =   1  'Right Justify
      BorderStyle     =   1  'Fixed Single
      Caption         =   "0.00"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   390
      Left            =   16275
      TabIndex        =   21
      Top             =   7875
      Width           =   1965
   End
   Begin VB.Label Label6 
      BackStyle       =   0  'Transparent
      Caption         =   "Total A:"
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
      Height          =   375
      Left            =   16275
      TabIndex        =   20
      Top             =   6600
      Width           =   1980
   End
   Begin VB.Label lbltotA 
      Alignment       =   1  'Right Justify
      BorderStyle     =   1  'Fixed Single
      Caption         =   "0.00"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   390
      Left            =   16275
      TabIndex        =   19
      Top             =   6975
      Width           =   1965
   End
   Begin VB.Line Line5 
      BorderColor     =   &H008E0EED&
      BorderWidth     =   2
      X1              =   10320
      X2              =   11640
      Y1              =   8160
      Y2              =   8160
   End
   Begin VB.Label Label4 
      Alignment       =   2  'Center
      BackColor       =   &H008E0EED&
      BackStyle       =   0  'Transparent
      Caption         =   "GENERAR  Y CONSULTAR PAQUETE DE DOCUMENTOS"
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
      Height          =   615
      Left            =   1275
      TabIndex        =   1
      Top             =   0
      Width           =   15255
   End
End
Attribute VB_Name = "frmPaquetesDocumentosCpas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'''Option Explicit
'''
Private Sub MostrarDatos()
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    Dim r As Double
    Dim varFiltro As String
    lbltotA = "0.00"
    lblTotB = "0.00"
    lbltotAB = "0.00"
    
    If optTodosT Then varFiltro = "'A','B'"
    If optFacturas Then varFiltro = "'A'"
    If optRemisiones Then varFiltro = "'B'"

    Dim sumaA, sumaB, Total
    sumaA = 0
    sumaB = 0
    Total = 0
    

    rs.Open "select e.*, p.proveedor as nomprov from encKardexMP e  " & _
    "inner join proveedores p  on e.Proveedor = p.cveproveedor where e.estatus='A' and  e.tipo in( " & varFiltro & ") and  e.paquete = 0 and e.concepto=6 and e.fechamov between '20000101' and '" & FechaFormatoSQL(dtpAl) & " ' order by e.foliokardexmp", de.cn, adOpenKeyset, adLockReadOnly

     sprDetalle.MaxRows = 0
     If rs.RecordCount > 0 Then
        rs.MoveFirst
        r = 1
        With sprDetalle
            .MaxRows = rs.RecordCount
            Do While Not rs.EOF
                .Row = r
                .Col = 1: .Text = rs!referencia
                .Col = 2: .Text = rs!Fechamov
                .Col = 3: .Text = Format(rs!Total, "###,###,##0.00")
                .Col = 4: .Text = rs!nomprov
                .Col = 5: .Text = rs!tipo
                
                .Col = 6: .Text = rs!Explosion
                .Col = 8: .Text = rs!foliokardexmp
                r = r + 1
                rs.MoveNext
            Loop
        End With
        btnTodas_Click

    Else
        MsgBox "No hay documentos para generar paquetes", vbCritical, "Mensaje": sprDetalle.MaxRows = 0: Exit Sub
    End If

End Sub

Private Sub btnBuscar_Click()
frmBusPaquete.Show 1
txtPaquete = varPaquete
txtPaquete_Validate False
End Sub
Private Sub MuestraPaquete()
 Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    Dim r As Double
    Dim varFiltro As String

    If Trim(txtPaquete) = "" Then
        MsgBox "El paquete no es valido ", vbCritical, "CCalzado"
        Exit Sub
    End If
    


    rs.Open "select * from vwpaquetes where paquete=" & txtPaquete & " order by foliokardexmp", de.cn, adOpenKeyset, adLockReadOnly
     sprDetalle.MaxRows = 0
     If rs.RecordCount > 0 Then
        rs.MoveFirst
        r = 1
        With sprDetalle
            .MaxRows = rs.RecordCount
            Do While Not rs.EOF
                .Row = r
                .Col = 1: .Text = rs!referencia
                .Col = 2: .Text = rs!Fechamov
                .Col = 3: .Text = Format(rs!Total, "###,###,##0.00")
                .Col = 4: .Text = rs!Proveedor
                .Col = 5: .Text = rs!tipo
                .Col = 6: .Text = rs!Explosion
                .Col = 7: .Value = 1
                .Col = 8: .Text = rs!foliokardexmp
                r = r + 1
                rs.MoveNext
            Loop
        End With
        Frame1.Visible = False

    Else
        MsgBox "No hay documentos para generar paquetes", vbCritical, "Mensaje": sprDetalle.MaxRows = 0: Exit Sub
    End If

End Sub
Private Sub btnImpPaquete_Click()
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    Dim rsE As ADODB.Recordset
    Set rsE = New ADODB.Recordset
    Dim r As Double


    If Trim(Me.txtPaquete) = "" Then MsgBox "Indica el numero de paquete", vbCritical, "Error": Exit Sub

    rsE.Open "Select * from EnckardexMP where Paquete = '" & Val(txtPaquete) & "' ", de.cn, adOpenKeyset, adLockReadOnly
    If rsE.RecordCount = 0 Then
        MsgBox "Numero de paquete no valido", vbExclamation, "MENSAJE": Exit Sub
    End If


      With arPaqueteDeDocumentos
        .adoDatos.ConnectionString = de.cn.ConnectionString
        .adoDatos.Source = "select * from (select 'ADICIONALES' AS TIPO, e.foliokardexmp, e.Concepto, e.fechamov as fec_entr, e.tipo as tipo_entr, e.referencia, e.total,e.iva," & _
            "e.Paquete, e.Explosion, p.proveedor as nom_prov, SUM(d.importe) as importe from encKardexmp e " & _
            "inner join proveedores p  on e.proveedor = p.cveproveedor " & _
            "INNER JOIN detkardexmp D ON e.foliokardexmp = d.foliokardexmp " & _
            "Where Explosion = 0 and e.matdir = 1" & _
            "GROUP BY e.FolioKardexMP, e.Concepto, e.FechaMov, e.Tipo , e.Referencia, e.Total,e.iva, e.paquete, e.explosion, p.Proveedor " & _
            "Having Count(d.Material) > 0 " & _
            "Union select 'EXPLOSION' AS TIPO, e.FolioKardexMP, e.Concepto, e.FechaMov, e.Tipo as tipo_entr, e.Referencia, e.Total,e.iva, e.paquete, e.Explosion,p.Proveedor, SUM(d.importe) as importe " & _
            "from EncKardexMP e " & _
            "inner join proveedores p  on e.Proveedor = p.cveProveedor inner join detkardexmp d on e.foliokardexmp = d.foliokardexmp " & _
            "where Explosion > 0 " & _
            "GROUP BY e.FolioKardexMP, e.Concepto, e.FechaMov, e.Tipo , e.Referencia, e.Total,e.iva, e.paquete, e.explosion, p.Proveedor " & _
            "Having Count(d.Material) > 0 " & _
            "Union select 'INDIRECTOS' AS TIPO, e.FolioKardexMP, e.Concepto, e.FechaMov, e.Tipo as tipo_entr, e.Referencia, e.Total,e.iva, e.paquete, e.Explosion, p.Proveedor, SUM(d.importe) as importe " & _
            "from EncKardexMP e " & _
            "inner join Proveedores p  on e.Proveedor = p.cveProveedor " & _
            "INNER JOIN DetKardexMP D ON E.FolioKardexMP = D.FolioKardexMP where e.matdir = 0 and explosion = 0" & _
            "GROUP BY e.FolioKardexMP, e.Concepto, e.FechaMov, e.Tipo, e.Referencia, e.Total,e.iva, e.paquete, e.Explosion, p.Proveedor " & _
            "Union select 'ESPECIALES' AS TIPO, e.FolioKardexMP, e.Concepto, e.FechaMov, e.Tipo as tipo_entr, e.Referencia, e.Total,e.iva, e.paquete, e.Explosion, p.Proveedor, SUM(d.importe) as importe " & _
            "from EncKardexMP e " & _
            "inner join Proveedores p  on e.Proveedor = p.cveProveedor " & _
            "INNER JOIN DetKardexMPGENERICO D ON E.FolioKardexMP = D.FolioKardexMP where e.matdir = 0 and explosion = 0" & _
            "GROUP BY e.FolioKardexMP, e.Concepto, e.FechaMov, e.Tipo, e.Referencia, e.Total,e.iva, e.paquete, e.Explosion, p.Proveedor " & _
            ") d Where paquete = '" & Val(txtPaquete) & "' and Concepto = 6 ORDER BY TIPO, nom_prov, FolioKardexMP"

        '" select * from " & _
         "( " & _
        "select 'ADICIONALES' AS TIPO, e.foliokardexmp, e.fechamov, e.tipo as tipo_entr, e.referencia, e.total, e.Paquete, e.Explosion, p.proveedor as nom_prov from encKardexmp e inner join proveedores p  on e.proveedor = p.cveproveedor INNER JOIN detkardexmp D ON e.foliokardexmp = d.folikardexmp  where  Explosion = 0 " & _
        "GROUP BY Num_Entr, Fec_Entr, Tip_Entr, Fac_Entr, Tot_Entr, paquete,explosion, nom_prov HAVING COUNT(D.dMat_Entr) >0" & _
        "Union " & _
        "select 'EXPLOSION' AS TIPO, Num_Entr, Fec_Entr, Tip_Entr, Fac_Entr, Tot_Entr, PAQUETE, Explosion, NOM_PROV from encentradas e inner join proveedo p  on e.Pro_Entr = p.NUM_PROV  where Explosion > 0 " & _
        "Union " & _
        "select 'INDIRECTOS' AS TIPO, Num_Entr, Fec_Entr, Tip_Entr, Fac_Entr, Tot_Entr, PAQUETE, Explosion, NOM_PROV " & _
        "from encentradas e inner join proveedo p  on e.Pro_Entr = p.NUM_PROV " & _
        "INNER JOIN DETENTRADAS D ON E.Num_Entr = D.dNum_Entr " & _
        "where Explosion = 0 GROUP BY Num_Entr, Fec_Entr, Tip_Entr, Fac_Entr, Tot_Entr, paquete,explosion, nom_prov HAVING COUNT(D.dMat_Entr) <1" & _
        ") d " & _
        "Where paquete = " & Val(txtPaquete) & " " & _
        "ORDER BY TIPO, nom_prov, Num_Entr"



        .lblFecha = FechaYHoraNormalServidor
''         .lblFecha = FechaYHoraNormalServidor
''         Dim varCantPed As Double
''         Dim varCantSur As Double
        .lblPaquete = "PAQUETE DE DOCUMENTOS No." & Val(txtPaquete) & ""
'

        .PageSettings.LeftMargin = 655
        .PageSettings.RightMargin = 10
        .PageSettings.TopMargin = 1000
        .PageSettings.BottomMargin = 300

       '' .Label27 = "EXPLOSION DE MATERIALES DE LA EXPLOSION " & txtExplosion & ""

        .Show
    End With

    Exit Sub

End Sub

Private Sub btnNuevo_Click()
Frame1.Visible = True
sprDetalle.MaxRows = 0
txtPaquete = ""
lbltotA = "0.00"
    lblTotB = "0.00"
    lbltotAB = "0.00"
End Sub

Private Sub btnPaquete_Click()
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    Dim rsFolio As ADODB.Recordset
    Set rsFolio = New ADODB.Recordset
    Dim varTrans As Boolean


    Dim r As Double
    Dim varFiltro As String

'AQUI AGREGUE EL PERMISO
varAutorizado = "NO AUTORIZADO"
    varProceso = "PaquetesOC"
    frmContraseña.Show 1
    
    If varAutorizado = "NO AUTORIZADO" Then: Exit Sub





    With sprDetalle
    If .MaxRows > 0 Then
        For r = 1 To .MaxRows
            .Row = r
            .Col = 7
            If .Value = 1 Then
                .Col = 8
                If Trim(varFiltro) = "" Then
                    varFiltro = "  foliokardexmp in('" & Trim(.Text) & "'"
                Else
                    varFiltro = "" & varFiltro & ", '" & Trim(.Text) & "'"
                End If
            End If
        Next
    End If
    End With
    If varFiltro = "" Then
        MsgBox "No se ha indicado una documento", vbExclamation, "Mensaje": Exit Sub
    End If






'    If optFacturas Then varFiltro = " vardiltro and A"
'    If optRemisiones Then varFiltro = "B"

    varTrans = False


    de.cn.BeginTrans
    varTrans = True

    If rs.State = 1 Then rs.Close
    rs.Open "select * from enckardexMP E  " & _
    "inner join proveedores p  on e.proveedor = p.cveproveedor where " & varFiltro & " )and paquete=0 and concepto=6", de.cn, adOpenKeyset, adLockReadOnly


    If rs.RecordCount > 0 Then
    If rsFolio.State = 1 Then rsFolio.Close
    rsFolio.Open "select isnull(max(Paquete),0) + 1 as FolPaq from enckardexMP ", de.cn, adOpenKeyset, adLockReadOnly

    de.cn.Execute "update enckardexMP set paquete = " & rsFolio!folpaq & "  , UsuarioPaquete = '" & varUsuario & "', FechaPaquete = '" & FechaYHoraServidor & "' where " & varFiltro & ") and paquete = 0 and concepto=6  "
    txtPaquete = rsFolio!folpaq
    End If

    de.cn.CommitTrans
    varTrans = False


    MsgBox "Paquete generado con éxito", vbInformation, "Mensaje"
    txtPaquete_Validate False
    'MostrarDatos
    btnImpPaquete_Click
    Exit Sub

error:
    If varTrans Then de.cn.RollbackTrans
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnTodas_Click()
     Dim r As Double

    With sprDetalle
        If .MaxRows > 0 Then
            For r = 1 To .MaxRows
                .Row = r
                .Col = 7: .Value = 1
            Next
        End If
    End With

End Sub
Private Sub sumaAyB()
Dim r As Double
Dim sumaA, sumaB
sumaA = 0
sumaB = 0
lbltotA = "0.00"
lblTotB = "0.00"
lbltotAB = "0.00"

    With sprDetalle
        If .MaxRows > 0 Then
            For r = 1 To .MaxRows
                .Row = r
                .Col = 7
                If .Value = 1 Then
                    .Col = 5
                    If .Text = "A" Then
                        .Col = 3
                        sumaA = sumaA + CDbl(.Text)
                    Else
                        .Col = 3
                        sumaB = sumaB + CDbl(.Text)
                    End If
                
                End If
            Next
        End If
    End With
lbltotA = Format(sumaA, "###,###,##0.00")
lblTotB = Format(sumaB, "###,###,##0.00")
lbltotAB = Format(sumaA + sumaB, "###,###,##0.00")

End Sub
Private Sub btnNinguno_Click()
    Dim r As Double

    With sprDetalle
        If .MaxRows > 0 Then
            For r = 1 To .MaxRows
                .Row = r
                .Col = 7: .Value = 0
            Next
        End If
    End With

End Sub
'''
'''Private Sub Command1_Click()
'''    MostrarDatos
'''End Sub
'''
'''Private Sub Form_Load()
'''    'MostrarDatos
'''   dtpAl = Date
'''   dtpDel = Date
'''   sprDetalle.MaxRows = 0
'''End Sub
'''
'''Private Sub optFacturas_Click()
'''    MostrarDatos
'''End Sub
'''
'''Private Sub optRemisiones_Click()
'''    MostrarDatos
'''End Sub
'''
'''Private Sub optTodosT_Click()
'''     MostrarDatos
'''End Sub
'''
'''Private Sub txtPaquete_KeyPress(KeyAscii As Integer)
'''    If KeyAscii = 13 Then
'''        If Trim(txtPaquete) <> "" Then
'''            txtPaquete_Validate True
'''
'''        End If
'''    End If
'''End Sub
'''
'''Private Sub txtPaquete_Validate(Cancel As Boolean)
'''    If Trim(txtPaquete) = "" Then Exit Sub
'''    btnImpPaquete.Visible = True
'''    Dim rs As ADODB.Recordset
'''    Set rs = New ADODB.Recordset
'''
'''    rs.Open "select * from enckardexMP where paquete = '" & Val(txtPaquete) & "'", de.cn, adOpenKeyset, adLockReadOnly
'''    If rs.RecordCount > 0 Then
'''      btnImpPaquete_Click
'''    Else
'''
'''    MsgBox "Numero de paquete no valido", vbExclamation, "MENSAJE": Exit Sub
'''
'''    End If
'''End Sub
Private Sub Command1_Click()
    MostrarDatos
End Sub

Private Sub Form_Load()
dtpDel = Date
dtpAl = Date
End Sub

Private Sub sprDetalle_ButtonClicked(ByVal Col As Long, ByVal Row As Long, ByVal ButtonDown As Integer)
If Col = 7 Then sumaAyB
End Sub

Private Sub txtPaquete_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
    txtPaquete_Validate False
End If
End Sub

Private Sub txtPaquete_Validate(Cancel As Boolean)
If Trim(txtPaquete) = "" Then
    frmBusPaquete.Show 1
    If varPaquete = "" Then varPaquete = 0
    txtPaquete = varPaquete
End If
MuestraPaquete

End Sub
