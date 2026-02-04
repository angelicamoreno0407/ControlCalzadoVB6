VERSION 5.00
Object = "{F856EC8B-F03C-4515-BDC6-64CBD617566A}#8.0#0"; "fpSPR80.OCX"
Begin VB.Form frmCapMObraMasiva 
   BackColor       =   &H00BF6624&
   Caption         =   "Captura de mano de obra "
   ClientHeight    =   9435
   ClientLeft      =   165
   ClientTop       =   555
   ClientWidth     =   18975
   LinkTopic       =   "Form1"
   ScaleHeight     =   9435
   ScaleWidth      =   18975
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton btnImpNinguno 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Imp. Ninguno"
      Height          =   315
      Left            =   15075
      Style           =   1  'Graphical
      TabIndex        =   34
      Top             =   3750
      Width           =   1065
   End
   Begin VB.CommandButton btnImpTodos 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Imp. Todos"
      Height          =   315
      Left            =   14100
      Style           =   1  'Graphical
      TabIndex        =   33
      Top             =   3750
      Width           =   915
   End
   Begin VB.CommandButton btnConsultar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Consultar"
      CausesValidation=   0   'False
      DragIcon        =   "frmCapMObraMasiva.frx":0000
      Height          =   735
      Left            =   5625
      MaskColor       =   &H8000000D&
      Picture         =   "frmCapMObraMasiva.frx":08CA
      Style           =   1  'Graphical
      TabIndex        =   32
      ToolTipText     =   "Imprimir"
      Top             =   2325
      Width           =   810
   End
   Begin VB.CommandButton btnTodasCorridas 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Todas"
      Height          =   315
      Left            =   8175
      Style           =   1  'Graphical
      TabIndex        =   26
      Top             =   600
      Width           =   915
   End
   Begin VB.CommandButton btnNingunaCorrida 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Ninguna"
      Height          =   315
      Left            =   9150
      Style           =   1  'Graphical
      TabIndex        =   25
      Top             =   600
      Width           =   915
   End
   Begin VB.CommandButton btnNingunaComb 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Ninguna"
      Height          =   315
      Left            =   14925
      Style           =   1  'Graphical
      TabIndex        =   24
      Top             =   600
      Width           =   915
   End
   Begin VB.CommandButton btnTodasComb 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Todas"
      Height          =   315
      Left            =   13950
      Style           =   1  'Graphical
      TabIndex        =   23
      Top             =   600
      Width           =   915
   End
   Begin VB.CommandButton btnLlenaComb 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Mostrar"
      CausesValidation=   0   'False
      DragIcon        =   "frmCapMObraMasiva.frx":1194
      Height          =   735
      Left            =   7200
      MaskColor       =   &H8000000D&
      Picture         =   "frmCapMObraMasiva.frx":1A5E
      Style           =   1  'Graphical
      TabIndex        =   22
      ToolTipText     =   "Imprimir"
      Top             =   150
      Width           =   735
   End
   Begin VB.CommandButton btnAgregaRen 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Agregar Renglón"
      Height          =   900
      Left            =   5625
      Picture         =   "frmCapMObraMasiva.frx":2328
      Style           =   1  'Graphical
      TabIndex        =   21
      Top             =   3150
      Width           =   1380
   End
   Begin VB.CommandButton btnSalir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Salir"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   3000
      Picture         =   "frmCapMObraMasiva.frx":2B38
      Style           =   1  'Graphical
      TabIndex        =   18
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnGuardar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Guardar"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   1490
      Picture         =   "frmCapMObraMasiva.frx":3053
      Style           =   1  'Graphical
      TabIndex        =   17
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnBuscar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Buscar"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   730
      Picture         =   "frmCapMObraMasiva.frx":363E
      Style           =   1  'Graphical
      TabIndex        =   16
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnNuevo 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Nuevo"
      Height          =   735
      Left            =   0
      Picture         =   "frmCapMObraMasiva.frx":3A9B
      Style           =   1  'Graphical
      TabIndex        =   15
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnImprimir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Imprimir"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   2220
      MaskColor       =   &H8000000D&
      Picture         =   "frmCapMObraMasiva.frx":4365
      Style           =   1  'Graphical
      TabIndex        =   14
      ToolTipText     =   "Imprimir"
      Top             =   0
      Width           =   735
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00BF6624&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   3195
      Left            =   375
      TabIndex        =   2
      Top             =   825
      Width           =   5220
      Begin VB.Frame Frame2 
         BackColor       =   &H00BF6624&
         Caption         =   "Clientes"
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
         Height          =   840
         Left            =   150
         TabIndex        =   27
         Top             =   750
         Width           =   4140
         Begin VB.TextBox txtCliente 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   2775
            TabIndex        =   30
            Top             =   225
            Visible         =   0   'False
            Width           =   915
         End
         Begin VB.OptionButton optTodosCtes 
            BackColor       =   &H00BF6624&
            Caption         =   "Todos"
            ForeColor       =   &H00FFFFFF&
            Height          =   240
            Left            =   225
            TabIndex        =   29
            Top             =   225
            Value           =   -1  'True
            Width           =   990
         End
         Begin VB.OptionButton optSoloUnCte 
            BackColor       =   &H00BF6624&
            Caption         =   "Solo uno"
            ForeColor       =   &H00FFFFFF&
            Height          =   240
            Left            =   1650
            TabIndex        =   28
            Top             =   225
            Width           =   990
         End
         Begin VB.Label lblCliente 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            ForeColor       =   &H00FFFFFF&
            Height          =   240
            Left            =   225
            TabIndex        =   31
            Top             =   525
            Visible         =   0   'False
            Width           =   3540
         End
      End
      Begin VB.CheckBox chkImprimir 
         BackColor       =   &H00BF6624&
         Caption         =   "Imprimir"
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
         Height          =   240
         Left            =   150
         TabIndex        =   20
         Top             =   2775
         Value           =   1  'Checked
         Width           =   2415
      End
      Begin VB.TextBox txtEstilo 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   825
         TabIndex        =   12
         Top             =   300
         Width           =   840
      End
      Begin VB.TextBox txtDepartamento 
         Alignment       =   2  'Center
         Height          =   300
         Left            =   930
         TabIndex        =   5
         Top             =   1725
         Width           =   800
      End
      Begin VB.TextBox txtFraccion 
         Alignment       =   2  'Center
         Height          =   300
         Left            =   1080
         TabIndex        =   4
         Top             =   2055
         Width           =   800
      End
      Begin VB.TextBox txtCosto 
         Alignment       =   1  'Right Justify
         Height          =   300
         Left            =   825
         TabIndex        =   3
         Top             =   2400
         Width           =   1395
      End
      Begin VB.Label lblEstilo 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H00FFFFFF&
         Height          =   240
         Left            =   1800
         TabIndex        =   13
         Top             =   375
         Width           =   2340
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "Estilo:"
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
         Height          =   240
         Left            =   150
         TabIndex        =   11
         Top             =   375
         Width           =   540
      End
      Begin VB.Label Label10 
         BackStyle       =   0  'Transparent
         Caption         =   "Depto.:"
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
         Height          =   195
         Left            =   135
         TabIndex        =   10
         Top             =   1755
         Width           =   720
      End
      Begin VB.Label lblDepartamento 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H8000000E&
         Height          =   255
         Left            =   1800
         TabIndex        =   9
         Top             =   1725
         Width           =   3285
      End
      Begin VB.Label Label8 
         BackStyle       =   0  'Transparent
         Caption         =   "Fracción:"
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
         Height          =   195
         Left            =   135
         TabIndex        =   8
         Top             =   2115
         Width           =   915
      End
      Begin VB.Label lblFraccion 
         BackStyle       =   0  'Transparent
         ForeColor       =   &H8000000E&
         Height          =   255
         Left            =   1950
         TabIndex        =   7
         Top             =   2100
         Width           =   3060
      End
      Begin VB.Label Label6 
         BackStyle       =   0  'Transparent
         Caption         =   "Costo:"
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
         Height          =   195
         Left            =   135
         TabIndex        =   6
         Top             =   2475
         Width           =   675
      End
   End
   Begin FPSpreadADO.fpSpread sprComb 
      Height          =   2790
      Left            =   10575
      TabIndex        =   0
      Top             =   900
      Width           =   5790
      _Version        =   524288
      _ExtentX        =   10213
      _ExtentY        =   4921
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
      MaxCols         =   3
      MaxRows         =   1
      SpreadDesigner  =   "frmCapMObraMasiva.frx":4C2F
   End
   Begin FPSpreadADO.fpSpread sprDet 
      Height          =   5175
      Left            =   300
      TabIndex        =   1
      Top             =   4125
      Width           =   15960
      _Version        =   524288
      _ExtentX        =   28152
      _ExtentY        =   9128
      _StockProps     =   64
      EditModeReplace =   -1  'True
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      MaxCols         =   20
      MaxRows         =   1
      SpreadDesigner  =   "frmCapMObraMasiva.frx":5176
   End
   Begin FPSpreadADO.fpSpread sprCorridas 
      Height          =   3090
      Left            =   7200
      TabIndex        =   19
      Top             =   900
      Width           =   3240
      _Version        =   524288
      _ExtentX        =   5715
      _ExtentY        =   5450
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
      MaxCols         =   3
      MaxRows         =   1
      SpreadDesigner  =   "frmCapMObraMasiva.frx":5BE5
   End
End
Attribute VB_Name = "frmCapMObraMasiva"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub MuestraDatos()
If Trim(txtDepartamento) = "" Then Exit Sub
    If Val(txtEstilo) = 0 Then MsgBox "Indique un estilo válido.", vbCritical, "Mensaje": txtEstilo.SetFocus: Exit Sub
    If Val(txtDepartamento) = 0 Then MsgBox "Indique un departamento válido.", vbCritical, "Mensaje": txtDepartamento.SetFocus: Exit Sub
    If Val(txtFraccion) = 0 Then MsgBox "Indique una fracción válida.", vbCritical, "Mensaje": txtFraccion.SetFocus: Exit Sub
    
    If sprCorridas.MaxRows = 0 Then MsgBox "No existen corridas seleccionadas.", vbCritical, "Mensaje": Exit Sub
    If sprComb.MaxRows = 0 Then MsgBox "No existen combinaciones seleccionadas.", vbCritical, "Mensaje": Exit Sub
    
    Dim varFiltroCte As String
    
    Dim rs As ADODB.Recordset
    Dim rsMO As ADODB.Recordset
    Dim rsComb As ADODB.Recordset
    
    Set rs = New ADODB.Recordset
    Set rsMO = New ADODB.Recordset
    Set rsComb = New ADODB.Recordset
    
    Dim varFiltro As ADODB.Recordset
    Dim varFiltroCorridas As String
    Dim varFiltroComb As String
    Dim varComb As Double
    
    Dim r As Double
    
    sprDet.MaxRows = 0
    
    If optSoloUnCte Then
        If Trim(txtCliente) = "" Then MsgBox "Indique el cliente.", vbCritical, "Mensaje": Exit Sub
        
        varFiltroCte = " and cvecliente = " & Val(txtCliente)
    End If
    
    ' valido que por lo menos se seleccione una combinación
    With sprComb
        If .MaxRows > 0 Then
            For r = 1 To .MaxRows
                .Row = r
                .Col = 3
                If .Value Then
                    .Col = 1
                    If Trim(varFiltroComb) = "" Then
                        varFiltroComb = " and cvecomb in(" & Val(.Text)
                    Else
                        varFiltroComb = varFiltroComb & ", " & Val(.Text)
                    End If
                End If
            Next
        End If
    End With
    If Trim(varFiltroComb) = "" Then MsgBox "Debe seleccionar por lo menos una combinación.", vbCritical, "Mensaje": Exit Sub
    
    ' filtro de corridas
    With sprCorridas
        If .MaxRows > 0 Then
            For r = 1 To .MaxRows
                .Row = r
                .Col = 3
                If .Value Then
                    .Col = 1
                    If Trim(varFiltroCorridas) = "" Then
                        varFiltroCorridas = " and cvecorrida in(" & Val(.Text)
                    Else
                        varFiltroCorridas = varFiltroCorridas & ", " & Val(.Text)
                    End If
                End If
            Next
        End If
    End With
    
    If Trim(varFiltroCorridas) = "" Then MsgBox "Debe seleccionar por lo menos una corrida.", vbCritical, "Mensaje": Exit Sub
    varFiltroCorridas = varFiltroCorridas & ")"
    
   ' recupero los registros con la corridas seleccionadas
    rs.Open "Select distinct cvecorrida, corrida from vwProductos where cveestilo = " & Val(txtEstilo) & varFiltroCorridas & varFiltroCte & " order by corrida ", de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        rs.MoveFirst
        With sprComb
            Do While Not rs.EOF
                For r = 1 To .MaxRows   ' barro el grid de las combinaciones
                    .Row = r
                    .Col = 3

                    If .Value Then  ' si está seleccionada la combinación
                        .Col = 1: varComb = Val(.Text)
                        ' recupero las combinaciones de cada uno de los registros del rs
                        If rsComb.State = 1 Then rsComb.Close
                        rsComb.Open "select * from vwproductos where cveestilo = " & Val(txtEstilo) & " and cvecorrida = " & rs!cvecorrida & " and cvecombinacion = " & varComb & varFiltroCte, de.cn, adOpenKeyset, adLockReadOnly
                            
                        If rsComb.RecordCount > 0 Then
                            rsComb.MoveFirst
                            
                            Do While Not rsComb.EOF
                                sprDet.MaxRows = sprDet.MaxRows + 1
                                sprDet.Row = sprDet.MaxRows
                                
                                sprDet.Col = 1: sprDet.Text = rsComb!Cveproducto
                                sprDet.Col = 2: sprDet.Text = rsComb!cvecorrida
                                sprDet.Col = 3: sprDet.Text = rsComb!Corrida
                                sprDet.Col = 4: sprDet.Text = rsComb!cvecombinacion
                                sprDet.Col = 5: sprDet.Text = rsComb!Combinacion
                                sprDet.Col = 6: sprDet.Text = rsComb!cvemarca
                                sprDet.Col = 7: sprDet.Text = rsComb!marca
                                sprDet.Col = 8: sprDet.Text = rsComb!cvecliente
                                sprDet.Col = 9: sprDet.Text = rsComb!cliente
                                sprDet.Col = 10: sprDet.Text = Val(txtDepartamento)
                                sprDet.Col = 11: sprDet.Text = lblDepartamento
                                sprDet.Col = 12: sprDet.Text = Val(txtFraccion)
                                sprDet.Col = 13: sprDet.Text = lblFraccion
                                
                                sprDet.Col = 14   ' costo anterior si existiera
                                If rsMO.State = 1 Then rsMO.Close
                                rsMO.Open "select * from mobra where producto = " & rsComb!Cveproducto & " and departamento = " & Val(txtDepartamento) & " and fraccion = " & Val(txtFraccion), de.cn, adOpenKeyset, adLockReadOnly
                                If rsMO.RecordCount > 0 Then sprDet.Text = Format(rsMO!Costo, "#,##0.0000") Else sprDet.Text = ""
                                
                                sprDet.Col = 15: sprDet.Text = ""
                                
                                sprDet.Col = 16: sprDet.Value = rsMO!imprimir
                                
                                rsComb.MoveNext
                            Loop
                        End If
                    End If
                Next
                
                rs.MoveNext
            Loop
        End With
    Else
        MsgBox "No existen productos con el estilo y corridas seleccionadas.", vbCritical, "Mensaje"
    End If
End Sub

Private Sub LlenaComb()
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    Dim varCorridas As String
    Dim varFiltro As String
    
    Dim r As Double
    
    sprComb.MaxRows = 0
    
    If Trim(txtEstilo) = "" Then Exit Sub
    
    varFiltro = "Where cveestilo = " & Val(txtEstilo)
    
    If optSoloUnCte Then
        If Trim(txtCliente) = "" Then MsgBox "Indique el cliente.", vbCritical, "Mensaje": txtCliente.SetFocus: Exit Sub
        
        varFiltro = varFiltro & " and cvecliente = " & Val(txtCliente)
    End If
    
    With sprCorridas
        If .MaxRows > 0 Then
            For r = 1 To .MaxRows
                .Row = r
                .Col = 3
                If .Value Then
                    .Col = 1
                    If Trim(varCorridas) = "" Then
                        varCorridas = " and cvecorrida in(" & Val(.Text)
                    Else
                        varCorridas = varCorridas & ", " & Val(.Text)
                    End If
                End If
            Next
        End If
    End With
    
    If Trim(varCorridas) = "" Then MsgBox "Debe seleccionar por lo menos una corrida.", vbCritical, "Mensaje": Exit Sub
    
    varCorridas = varCorridas & ")"
    
    rs.Open "select distinct  cveCombinacion, Combinacion " & _
        "From vwProductos " & _
        varFiltro & varCorridas, de.cn, adOpenKeyset, adLockReadOnly
    
    If rs.RecordCount > 0 Then
        rs.MoveFirst
        With sprComb
            Do While Not rs.EOF
                .MaxRows = .MaxRows + 1
                    .Row = .MaxRows
                    
                .Col = 1: .Text = rs!cvecombinacion
                .Col = 2: .Text = rs!Combinacion
                .Col = 3: .Value = 1
                rs.MoveNext
            Loop
        End With
    End If
End Sub


Private Sub LlenaCorr()
    If Trim(txtEstilo) = "" Then Exit Sub
    
    Dim varFiltro As String
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    sprCorridas.MaxRows = 0
    
    varFiltro = "Where cveestilo = " & Val(txtEstilo)
    
    If optSoloUnCte Then
        If Trim(txtCliente) = "" Then MsgBox "Indique el cliente.", vbCritical, "Mensaje": txtCliente.SetFocus: Exit Sub
        
        varFiltro = varFiltro & " and cvecliente = " & Val(txtCliente)
    End If
    
    rs.Open "select distinct  cveCorrida, Corrida " & _
        "From vwProductos " & _
        varFiltro, de.cn, adOpenKeyset, adLockReadOnly

    If rs.RecordCount > 0 Then
        rs.MoveFirst
        With sprCorridas
            Do While Not rs.EOF
                .MaxRows = .MaxRows + 1
                .Row = .MaxRows
                
                .Col = 1: .Text = rs!cvecorrida
                .Col = 2: .Text = rs!Corrida
                .Col = 3: .Value = True
                rs.MoveNext
            Loop
        End With
    Else
        MsgBox "No existen corridas para mostrar con los datos indicados.", vbCritical, "Mensaje"
    End If
End Sub

Private Sub btnAgregaRen_Click()
    On Error GoTo error
    
    If Val(txtEstilo) = 0 Then MsgBox "Indique un estilo válido.", vbCritical, "Mensaje": txtEstilo.SetFocus: Exit Sub
    If Val(txtDepartamento) = 0 Then MsgBox "Indique un departamento válido.", vbCritical, "Mensaje": txtDepartamento.SetFocus: Exit Sub
    If Val(txtFraccion) = 0 Then MsgBox "Indique una fracción válida.", vbCritical, "Mensaje": txtFraccion.SetFocus: Exit Sub
    If Val(Format(txtCosto, "#0.00")) <= 0 Then MsgBox "indique un costo válido.", vbCritical, "Mensaje": txtCosto.SetFocus: Exit Sub
    
    If sprCorridas.MaxRows = 0 Then MsgBox "No existen corridas seleccionadas.", vbCritical, "Mensaje": Exit Sub
    If sprComb.MaxRows = 0 Then MsgBox "No existen combinaciones seleccionadas.", vbCritical, "Mensaje": Exit Sub
    
    Dim rs As ADODB.Recordset
    Dim rsMO As ADODB.Recordset
    Dim rsComb As ADODB.Recordset
    Dim varFiltroCte As String
    
    Set rs = New ADODB.Recordset
    Set rsMO = New ADODB.Recordset
    Set rsComb = New ADODB.Recordset
    
    Dim varFiltro As ADODB.Recordset
    Dim varFiltroCorridas As String
    Dim varFiltroComb As String
    Dim varComb As Double
    
    Dim r As Double
    
    sprDet.MaxRows = 0
    
    If optSoloUnCte Then
        If Trim(txtCliente) = "" Then MsgBox "Indique el cliente.", vbCritical, "Mensaje": txtCliente.SetFocus: Exit Sub
        varFiltroCte = " and cvecliente = " & Val(txtCliente)
    End If
    
    ' valido que por lo menos se seleccione una combinación
    With sprComb
        If .MaxRows > 0 Then
            For r = 1 To .MaxRows
                .Row = r
                .Col = 3
                If .Value Then
                    .Col = 1
                    If Trim(varFiltroComb) = "" Then
                        varFiltroComb = " and cvecomb in(" & Val(.Text)
                    Else
                        varFiltroComb = varFiltroComb & ", " & Val(.Text)
                    End If
                End If
            Next
        End If
    End With
    If Trim(varFiltroComb) = "" Then MsgBox "Debe seleccionar por lo menos una combinación.", vbCritical, "Mensaje": Exit Sub
    varFiltroComb = varFiltroComb & ")"
    
    
    ' filtro de corridas
    With sprCorridas
        If .MaxRows > 0 Then
            For r = 1 To .MaxRows
                .Row = r
                .Col = 3
                If .Value Then
                    .Col = 1
                    If Trim(varFiltroCorridas) = "" Then
                        varFiltroCorridas = " and cvecorrida in(" & Val(.Text)
                    Else
                        varFiltroCorridas = varFiltroCorridas & ", " & Val(.Text)
                    End If
                End If
            Next
        End If
    End With
    
    If Trim(varFiltroCorridas) = "" Then MsgBox "Debe seleccionar por lo menos una corrida.", vbCritical, "Mensaje": Exit Sub
    varFiltroCorridas = varFiltroCorridas & ")"
    
    
    
   ' recupero los registros con la corridas seleccionadas
    rs.Open "Select distinct cvecorrida, corrida from vwProductos where cveestilo = " & Val(txtEstilo) & varFiltroCorridas & varFiltroCte & " order by corrida ", de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        rs.MoveFirst
        With sprComb
            Do While Not rs.EOF
                For r = 1 To .MaxRows   ' barro el grid de las combinaciones
                    .Row = r
                    .Col = 3

                    If .Value Then  ' si está seleccionada la combinación
                        .Col = 1: varComb = Val(.Text)
                        ' recupero las combinaciones de cada uno de los registros del rs
                        If rsComb.State = 1 Then rsComb.Close
                        rsComb.Open "select * from vwproductos where cveestilo = " & Val(txtEstilo) & " and cvecorrida = " & rs!cvecorrida & " and cvecombinacion = " & varComb & varFiltroCte, de.cn, adOpenKeyset, adLockReadOnly
                        If rsComb.RecordCount > 0 Then
                            rsComb.MoveFirst
                            
                            Do While Not rsComb.EOF
                                sprDet.MaxRows = sprDet.MaxRows + 1
                                sprDet.Row = sprDet.MaxRows
                                
                                sprDet.Col = 1: sprDet.Text = rsComb!Cveproducto
                                sprDet.Col = 2: sprDet.Text = rsComb!cvecorrida
                                sprDet.Col = 3: sprDet.Text = rsComb!Corrida
                                sprDet.Col = 4: sprDet.Text = rsComb!cvecombinacion
                                sprDet.Col = 5: sprDet.Text = rsComb!Combinacion
                                sprDet.Col = 6: sprDet.Text = rsComb!cvemarca
                                sprDet.Col = 7: sprDet.Text = rsComb!marca
                                sprDet.Col = 8: sprDet.Text = rsComb!cvecliente
                                sprDet.Col = 9: sprDet.Text = rsComb!cliente
                                sprDet.Col = 10: sprDet.Text = Val(txtDepartamento)
                                sprDet.Col = 11: sprDet.Text = lblDepartamento
                                sprDet.Col = 12: sprDet.Text = Val(txtFraccion)
                                sprDet.Col = 13: sprDet.Text = lblFraccion
                                
                                sprDet.Col = 14   ' costo anterior si existiera
                                If rsMO.State = 1 Then rsMO.Close
                                rsMO.Open "select * from mobra where producto = " & rsComb!Cveproducto & " and departamento = " & Val(txtDepartamento) & " and fraccion = " & Val(txtFraccion), de.cn, adOpenKeyset, adLockReadOnly
                                If rsMO.RecordCount > 0 Then sprDet.Text = Format(rsMO!Costo, "#,##0.0000") Else sprDet.Text = ""
                                
                                sprDet.Col = 15: sprDet.Text = Format(txtCosto, "#,##0.0000")
                                
                                sprDet.Col = 16
                                If chkImprimir.Value = 1 Then sprDet.Value = 1
                                
                                rsComb.MoveNext
                            Loop
                        End If
                    End If
                Next
                
                rs.MoveNext
            Loop
        End With
    Else
        MsgBox "No existen productos con el estilo y corridas seleccionadas.", vbCritical, "Mensaje"
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnBuscar_Click()
    On Error GoTo error
    MuestraDatos
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnConsultar_Click()
    On Error GoTo error
    
    Dim varFiltroComb As String
    Dim varFiltroCorridas As String
    Dim varFiltro As String
    
    Dim r As Double
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    sprDet.MaxRows = 0
    
    If Val(txtEstilo) = 0 Then MsgBox "Indique un estilo válido.", vbCritical, "Mensaje": txtEstilo.SetFocus: Exit Sub
    varFiltro = " where vwp.cveestilo = " & Val(txtEstilo)
    
    If Trim(txtDepartamento) <> "" Then varFiltro = varFiltro & " and d.cvedepartamento = " & Val(txtDepartamento)
    If Trim(txtFraccion) <> "" Then varFiltro = varFiltro & " and f.cvefraccion = " & Val(txtFraccion)
    
    ' valido que por lo menos se seleccione una combinación
    With sprComb
        If .MaxRows > 0 Then
            For r = 1 To .MaxRows
                .Row = r
                .Col = 3
                If .Value Then
                    .Col = 1
                    If Trim(varFiltroComb) = "" Then
                        varFiltroComb = " and vwp.cvecombinacion in(" & Val(.Text)
                    Else
                        varFiltroComb = varFiltroComb & ", " & Val(.Text)
                    End If
                End If
            Next
        End If
    End With
    If Trim(varFiltroComb) = "" Then MsgBox "Debe seleccionar por lo menos una combinación.", vbCritical, "Mensaje": Exit Sub
    varFiltroComb = varFiltroComb & ")"
    
    ' filtro de corridas
    With sprCorridas
        If .MaxRows > 0 Then
            For r = 1 To .MaxRows
                .Row = r
                .Col = 3
                If .Value Then
                    .Col = 1
                    If Trim(varFiltroCorridas) = "" Then
                        varFiltroCorridas = " and vwp.cvecorrida in(" & Val(.Text)
                    Else
                        varFiltroCorridas = varFiltroCorridas & ", " & Val(.Text)
                    End If
                End If
            Next
        End If
    End With
    
    If Trim(varFiltroCorridas) = "" Then MsgBox "Debe seleccionar por lo menos una corrida.", vbCritical, "Mensaje": Exit Sub
    varFiltroCorridas = varFiltroCorridas & ")"
    
    rs.Open "select vwp.cveProducto, vwp.cveCorrida, vwp.Corrida, vwp.cveCombinacion, vwp.Combinacion, vwp.cveMarca, vwp.Marca, vwp.cvecliente, vwp.cliente, d.cveDepartamento, d.Departamento, f.CveFraccion, f.Fraccion, mo.Costo, mo.Imprimir " & _
        "from MObra mo " & _
        "inner join vwProductos vwp on mo.Producto = vwp.cveProducto " & _
        "inner join DeptosProd d on mo.Departamento = d.cveDepartamento " & _
        "inner join Fracciones f on mo.Fraccion = f.CveFraccion " & _
        varFiltro & varFiltroComb & varFiltroCorridas, de.cn, adOpenKeyset, adLockReadOnly
    
    If rs.RecordCount > 0 Then
        rs.MoveFirst
        With sprDet
            Do While Not rs.EOF
                .MaxRows = .MaxRows + 1
                .Row = .MaxRows
                .Col = 1: .Text = rs!Cveproducto
                .Col = 2: .Text = rs!cvecorrida
                .Col = 3: .Text = rs!Corrida
                .Col = 4: .Text = rs!cvecombinacion
                .Col = 5: .Text = rs!Combinacion
                .Col = 6: .Text = rs!cvemarca
                .Col = 7: .Text = rs!marca
                .Col = 8: .Text = rs!cvecliente
                .Col = 9: .Text = rs!cliente
                .Col = 10: .Text = rs!cvedepartamento
                .Col = 11: .Text = rs!Departamento
                .Col = 12: .Text = rs!cveFraccion
                .Col = 13: .Text = rs!fraccion
                .Col = 14: .Text = Format(rs!Costo, "#,##0.0000")
                .Col = 15: .Text = Format(rs!Costo, "#,##0.0000")
                .Col = 16: .Value = rs!imprimir
                
                rs.MoveNext
            Loop
        End With
    Else
        MsgBox "No existen datos para mostrar.", vbExclamation, "Mensaje"
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnGuardar_Click()
    On Error GoTo error
    
    If sprDet.MaxRows = 0 Then MsgBox "No existen datos para procesar.", vbCritical, "Mensaje": Exit Sub
    
    Dim varTrans As Boolean
    varTrans = False
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    Dim varProd As Double
    Dim varDepto As Integer
    Dim varFraccion As Double
    Dim varCosto As Double
    Dim varImprimir As Integer
    Dim r As Double
    
    '- probar el guardado masivo e individual de los destajos
    '-- se agregó la columna de imprimir
    
    ' verifico que todos los registros tengan precio cero
    With sprDet
        For r = 1 To .MaxRows
            .Row = r
            .Col = 15
            If Val(Format(.Text, "#0.00")) <= 0 Then MsgBox "Existen renglones sin precio. Proceso cancelado.", vbCritical, "Mensaje": Exit Sub
        Next
    End With
    
    de.cn.BeginTrans
    varTrans = True
    
    With sprDet
        For r = 1 To .MaxRows
            .Row = r
            
            .Col = 1: varProd = Val(.Text)
            .Col = 10: varDepto = Val(.Text)
            .Col = 12: varFraccion = Val(.Text)
            .Col = 15: varCosto = Val(Format(.Text, "#0.0000"))
            .Col = 16: varImprimir = .Value
            
            If rs.State = 1 Then rs.Close
            rs.Open "select * from mobra where producto = " & varProd & " and departamento = " & varDepto & " and fraccion = " & varFraccion, de.cn, adOpenKeyset, adLockReadOnly
            If rs.RecordCount > 0 Then
                de.cn.Execute "update mobra set costo = " & varCosto & ", imprimir = " & varImprimir & ", usuariomod = " & varUsuario & ", fechamod = '" & FechaServidor & "' where producto = " & varProd & " and departamento = " & varDepto & " and fraccion = " & varFraccion
            Else
                'aqui voy a checar que la fraccion ya exista en los productos
                
                Dim rsbusDup As ADODB.Recordset
                Set rsbusDup = New ADODB.Recordset
                rsbusDup.Open "select * from mobra where fraccion= " & varFraccion & " and producto in ( " & varProd & ")", de.cn, adOpenKeyset, adLockReadOnly
                If rsbusDup.RecordCount > 0 Then
                    MsgBox "El producto " & varProd & " ya tienen capturada la fraccion. No puede grabar", vbCritical, "Cuidado"
                    de.cn.RollbackTrans
                    Exit Sub
                End If
            
                de.cn.Execute "insert mobra values(" & varProd & ", " & varDepto & ", " & varFraccion & ", " & varCosto & ", " & varImprimir & ", " & varUsuario & ", '" & FechaServidor & "', 0, '20010101')"
            End If
        Next
    End With
    
    de.cn.CommitTrans
    varTrans = False
    
    MsgBox "Datos almacenados con éxito.", vbInformation, "Mensaje"
    MuestraDatos
    
    Exit Sub
    
error:
    If varTrans Then de.cn.RollbackTrans
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnImpNinguno_Click()
    On Error GoTo error
    Dim r As Double
    
    With sprDet
        If .MaxRows <= 0 Then Exit Sub
        
        For r = 1 To .MaxRows
            .Row = r
            .Col = 16: .Value = 0
        Next
    End With
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnImpTodos_Click()
    On Error GoTo error
    Dim r As Double
    
    With sprDet
        If .MaxRows <= 0 Then Exit Sub
        
        For r = 1 To .MaxRows
            .Row = r
            .Col = 16: .Value = 1
        Next
    End With
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnLlenaComb_Click()
    On Error GoTo error
    LlenaComb
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnNingunaCorrida_Click()
    On Error GoTo error
    Dim r As Integer
    
    sprComb.MaxRows = 0
    
    With sprCorridas
        If .MaxRows > 0 Then
            For r = 1 To .MaxRows
                .Row = r
                .Col = 3: .Value = False
            Next
        End If
    End With
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnNuevo_Click()
    txtDepartamento = ""
    txtFraccion = ""
    txtCosto = ""
    chkImprimir.Value = 1
End Sub

Private Sub btnSalir_Click()
    Unload Me
End Sub

Private Sub btnTodasCorridas_Click()
    On Error GoTo error
    Dim r As Integer
    
    With sprCorridas
        If .MaxRows > 0 Then
            For r = 1 To .MaxRows
                .Row = r
                .Col = 3: .Value = True
            Next
        End If
    End With
    
    LlenaComb
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub Form_Resize()
    On Error Resume Next
    
    sprComb.Width = Me.Width - 11200
    sprDet.Width = Me.Width - 900
    sprDet.Height = Me.Height - 5000
End Sub

Private Sub optSoloUnCte_Click()
    txtCliente.Visible = True
    lblCliente.Visible = True
    txtCliente = ""
    sprComb.MaxRows = 0
    sprCorridas.MaxRows = 0
    sprDet.MaxRows = 0
    
    txtCliente.SetFocus
End Sub

Private Sub optTodosCtes_Click()
    On Error GoTo error
    txtCliente.Visible = False
    lblCliente.Visible = False
    
    sprComb.MaxRows = 0
    sprCorridas.MaxRows = 0
    sprDet.MaxRows = 0
    
    If Trim(txtEstilo) <> "" Then LlenaCorr: LlenaComb
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub sprCorridas_Click(ByVal Col As Long, ByVal Row As Long)
    If Col = 3 Then sprComb.MaxRows = 0
End Sub

Private Sub sprDet_Click(ByVal Col As Long, ByVal Row As Long)
    On Error GoTo error
    
    Dim varTrans As Boolean
    varTrans = False
    
    With sprDet
        .Row = Row
        
        ' declaro variables
        If Col >= 17 Then
            Dim varProducto As Double
            Dim varDepto As String
            Dim varcveDepto As Integer
            Dim varFraccion As String
            Dim varcveFraccion As Integer
            Dim varcveComb As Double
            Dim varComb As String
            Dim varcveCorrida As Integer
            Dim varCorrida As String
            
            Dim rs As ADODB.Recordset
            Set rs = New ADODB.Recordset
            
            .Col = 1: varProducto = Val(.Text)
            
            .Col = 2: varcveCorrida = Val(.Text)
            .Col = 3: varCorrida = Trim(.Text)
            
            .Col = 4: varcveComb = Val(.Text)
            .Col = 5: varComb = Trim(.Text)
            
            .Col = 10: varcveDepto = Val(.Text)
            .Col = 11: varDepto = Trim(.Text)
            
            .Col = 12: varcveFraccion = Val(.Text)
            .Col = 13: varFraccion = Trim(.Text)
        End If
        
        
        
        If Col = 17 Then    ' borra renglón
            If MsgBox("¿Desea eliminar la mano de obra del   " & vbCr & vbCr & "Producto :   " & varProducto & vbCr & "Estilo:   " & lblEstilo & vbCr & "Corrida :  " & varcveCorrida & "   " & varCorrida & vbCr & "Combinación :    " & varcveComb & "   " & varComb & vbCr & "Departamento:   " & varcveDepto & "   " & varDepto & vbCr & "Fracción:   " & varcveFraccion & "   " & varFraccion, vbQuestion + vbYesNo + vbDefaultButton2, "¡¡ C O N F I R M A C I O N  !!") = vbNo Then Exit Sub
            
            de.cn.BeginTrans
            varTrans = True
        
            de.cn.Execute "delete mobra where producto = " & varProducto & " and departamento = " & varcveDepto & " and fraccion = " & varcveFraccion
        
            de.cn.CommitTrans
            varTrans = False
            
            MsgBox "Registro eliminado correctamente.", vbInformation, "Mensaje"
            
            .DeleteRows Row, 1
        End If
        
        If Col = 18 Then    ' borra la fracción en todas las COMBINACIONES del estilo
            If MsgBox("¿Desea eliminar la mano de obra del   " & vbCr & vbCr & "Estilo:   " & lblEstilo & vbCr & "Combinacion:   " & varcveComb & "    " & varComb & vbCr & "Departamento:   " & varcveDepto & "   " & varDepto & vbCr & "Fracción:   " & varcveFraccion & "   " & varFraccion, vbQuestion + vbYesNo + vbDefaultButton2, "¡¡ C O N F I R M A C I O N  !!") = vbNo Then Exit Sub
            
            de.cn.BeginTrans
            varTrans = True
            
            rs.Open "select * from vwproductos where cveestilo = " & Val(txtEstilo) & " and cvecombinacion = " & varcveComb, de.cn, adOpenKeyset, adLockReadOnly
            If rs.RecordCount > 0 Then
                rs.MoveFirst
                Do While Not rs.EOF
                    de.cn.Execute "delete mobra where producto = " & rs!Cveproducto & " and departamento = " & varcveDepto & " and fraccion = " & varcveFraccion
                    rs.MoveNext
                Loop
            End If
            
            de.cn.CommitTrans
            varTrans = False
            
            MsgBox "Registros eliminados correctamente.", vbInformation, "Mensaje"
            MuestraDatos
        End If
        
        If Col = 19 Then    ' borra la fracción en todas las CORRIDAS del estilo
            If MsgBox("¿Desea eliminar la mano de obra del   " & vbCr & vbCr & "Estilo:   " & lblEstilo & vbCr & "Corridas:   " & varcveCorrida & "    " & varCorrida & vbCr & "Departamento:   " & varcveDepto & "   " & varDepto & vbCr & "Fracción:   " & varcveFraccion & "   " & varFraccion, vbQuestion + vbYesNo + vbDefaultButton2, "¡¡ C O N F I R M A C I O N  !!") = vbNo Then Exit Sub
            
            de.cn.BeginTrans
            varTrans = True
            
            rs.Open "select * from vwproductos where cveestilo = " & Val(txtEstilo) & " and cvecorrida = " & varcveCorrida, de.cn, adOpenKeyset, adLockReadOnly
            If rs.RecordCount > 0 Then
                rs.MoveFirst
                Do While Not rs.EOF
                    de.cn.Execute "delete mobra where producto = " & rs!Cveproducto & " and departamento = " & varcveDepto & " and fraccion = " & varcveFraccion
                    rs.MoveNext
                Loop
            End If
            
            de.cn.CommitTrans
            varTrans = False
            
            MsgBox "Registros eliminados correctamente.", vbInformation, "Mensaje"
            MuestraDatos
        End If
        
        If Col = 20 Then    ' borra la fracción en todos los productos del ESTILO
            If MsgBox("¿Desea eliminar la mano de obra del   " & vbCr & vbCr & "Estilo:   " & lblEstilo & vbCr & "Departamento:   " & varcveDepto & "   " & varDepto & vbCr & "Fracción:   " & varcveFraccion & "   " & varFraccion, vbQuestion + vbYesNo + vbDefaultButton2, "¡¡ C O N F I R M A C I O N  !!") = vbNo Then Exit Sub
            
            de.cn.BeginTrans
            varTrans = True
            
            rs.Open "select * from vwproductos where cveestilo = " & Val(txtEstilo), de.cn, adOpenKeyset, adLockReadOnly
            If rs.RecordCount > 0 Then
                rs.MoveFirst
                Do While Not rs.EOF
                    de.cn.Execute "delete mobra where producto = " & rs!Cveproducto & " and departamento = " & varcveDepto & " and fraccion = " & varcveFraccion
                    rs.MoveNext
                Loop
            End If
            
            de.cn.CommitTrans
            varTrans = False
            
            MsgBox "Registros eliminados correctamente.", vbInformation, "Mensaje"
            MuestraDatos
        End If
    End With
    Exit Sub
    
error:
    If varTrans Then de.cn.RollbackTrans
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub sprDet_KeyPress(KeyAscii As Integer)
    With sprDet
        If .ActiveCol <> 15 Then KeyAscii = 0
    End With
End Sub

Private Sub txtCliente_Change()
    lblCliente = ""
    sprComb.MaxRows = 0
    sprCorridas.MaxRows = 0
    sprDet.MaxRows = 0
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
        If Trim(txtCliente) <> "" Then
            LlenaCorr
            LlenaComb
            btnImprimir.SetFocus: Exit Sub
        End If
    End If
    
    ValidaSoloEntero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtCliente_LostFocus()
    On Error GoTo error
    txtCliente_Validate True
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtCliente_Validate(Cancel As Boolean)
    On Error GoTo error
    If Trim(txtCliente) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select * from clientes where cvecliente = " & Val(txtCliente), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtCliente = rs!cvecliente
        lblCliente = rs!cliente
    Else
        MsgBox "No existe cliente con la clave indicada", vbCritical, "Mensaje"
        txtCliente = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub


Private Sub txtCosto_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If KeyAscii = 13 Then btnAgregaRen.SetFocus: Exit Sub
    
    ValidaSoloNumero KeyAscii
    ValidaDoblePunto txtCosto, KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtDepartamento_Change()
    lblDepartamento = ""
    txtFraccion = ""
    sprDet.MaxRows = 0
End Sub

Private Sub txtDepartamento_KeyPress(KeyAscii As Integer)
    On Error GoTo error

    If KeyAscii = 13 Then
        If Trim(txtDepartamento) = "" Then
            varAyudaCatalogo = "DeptosProd"
            varcveAyuda = ""
            frmAyudaCatalogos.Show 1
            txtDepartamento = varcveAyuda
        End If

        txtDepartamento_Validate True
        txtFraccion.SetFocus
        Exit Sub
    End If

    ValidaSoloEntero KeyAscii
    Exit Sub

error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtDepartamento_Validate(Cancel As Boolean)
    On Error GoTo error

    If Trim(txtDepartamento) = "" Then Exit Sub

    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset

    rs.Open "select cvedepartamento as clave, departamento as descripcion from DeptosProd  where cvedepartamento = " & Val(txtDepartamento), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtDepartamento = rs!Clave
        lblDepartamento = rs!Descripcion
    Else
        MsgBox "No existe departamento con esta clave", vbCritical, "Mensaje"
        txtDepartamento = ""
        txtDepartamento.SetFocus
    End If
    Exit Sub

error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtEstilo_Change()
    lblEstilo = ""
    sprComb.MaxRows = 0
    sprDet.MaxRows = 0
    sprCorridas.MaxRows = 0
    chkImprimir.Value = 1
End Sub

Private Sub txtEstilo_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If KeyAscii = 13 Then
        If Trim(txtEstilo) = "" Then
            varAyudaCatalogo = "Estilos"
            varcveAyuda = ""
            frmAyudaCatalogos.Show 1
            txtEstilo = varcveAyuda
        End If

        txtEstilo_Validate True
        If Trim(txtEstilo) <> "" Then txtDepartamento.SetFocus
        Exit Sub
    End If

    ValidaSoloEntero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtEstilo_Validate(Cancel As Boolean)
    On Error GoTo error
    If Trim(txtEstilo) = "" Then Exit Sub

    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset

    rs.Open "select * from estilos where cveestilo = " & Val(txtEstilo), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtEstilo = rs!cveestilo
        lblEstilo = rs!Estilo
        LlenaCorr
        LlenaComb
    Else
        MsgBox "No existe estilo con la clave indicada.", vbCritical, "Mensaje"
        txtEstilo = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtFraccion_Change()
    lblFraccion = ""
    txtCosto = ""
    sprDet.MaxRows = 0
End Sub

Private Sub txtFraccion_KeyPress(KeyAscii As Integer)
    On Error GoTo error

    If KeyAscii = 13 Then
        If Trim(txtFraccion) = "" Then
            varAyudaCatalogo = "Fracciones"
            varcveAyuda = ""
            frmAyudaCatalogos.Show 1
            txtFraccion = varcveAyuda
        End If

        txtFraccion_Validate True
        txtCosto.SetFocus
        Exit Sub
    End If

    ValidaSoloEntero KeyAscii
    Exit Sub

error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtFraccion_Validate(Cancel As Boolean)
    On Error GoTo error

    If Trim(txtFraccion) = "" Then Exit Sub

    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset

    rs.Open "select cvefraccion as clave, fraccion as descripcion from fracciones where cvefraccion = " & Val(txtFraccion), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        txtFraccion = rs!Clave
        lblFraccion = rs!Descripcion
    Else
        MsgBox "No existe fracción con esta clave", vbCritical, "Mensaje"
        txtFraccion = ""
    End If
    Exit Sub

error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnNingunaComb_Click()
    On Error GoTo error
    Dim r As Integer
    
    With sprComb
        If .MaxRows > 0 Then
            For r = 1 To .MaxRows
                .Row = r
                .Col = 3: .Value = False
            Next
        End If
    End With
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub


Private Sub btnTodasComb_Click()
    On Error GoTo error
    Dim r As Integer
    
    With sprComb
        If .MaxRows > 0 Then
            For r = 1 To .MaxRows
                .Row = r
                .Col = 3: .Value = True
            Next
        End If
    End With
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub
