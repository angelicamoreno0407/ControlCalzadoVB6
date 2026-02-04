VERSION 5.00
Object = "{F856EC8B-F03C-4515-BDC6-64CBD617566A}#8.0#0"; "fpSPR80.OCX"
Begin VB.Form frmActualizaMaterialConsumosxpieza 
   BackColor       =   &H00BF6624&
   Caption         =   "Actualización masiva de materiales x Pieza"
   ClientHeight    =   9345
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   20370
   LinkTopic       =   "Form1"
   ScaleHeight     =   9345
   ScaleWidth      =   20370
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton btnCancelar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Eliminar"
      Height          =   735
      Left            =   750
      Picture         =   "frmActualizaMaterialConsumosxpieza.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   33
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnMostrar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "Buscar"
      CausesValidation=   0   'False
      Height          =   1110
      Left            =   18375
      Picture         =   "frmActualizaMaterialConsumosxpieza.frx":0489
      Style           =   1  'Graphical
      TabIndex        =   17
      Top             =   375
      Width           =   885
   End
   Begin VB.Frame Frame1 
      Caption         =   "Filtro:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3165
      Left            =   0
      TabIndex        =   11
      Top             =   1575
      Width           =   20340
      Begin VB.CommandButton btnFilDepartamento 
         BackColor       =   &H0000FFFF&
         Caption         =   ">>"
         Height          =   390
         Left            =   13275
         Style           =   1  'Graphical
         TabIndex        =   32
         Top             =   2700
         Width           =   840
      End
      Begin VB.CommandButton btnFilCombinacion 
         BackColor       =   &H00FF80FF&
         Caption         =   ">>"
         Height          =   390
         Left            =   8025
         Style           =   1  'Graphical
         TabIndex        =   31
         Top             =   2700
         Width           =   840
      End
      Begin VB.CommandButton btnFilCorrida 
         BackColor       =   &H00FF8080&
         Caption         =   ">>"
         Height          =   390
         Left            =   3900
         Style           =   1  'Graphical
         TabIndex        =   30
         Top             =   2700
         Width           =   840
      End
      Begin VB.CommandButton btnFilEstilo 
         BackColor       =   &H00FFFF80&
         Caption         =   ">>"
         Height          =   390
         Left            =   675
         Style           =   1  'Graphical
         TabIndex        =   29
         Top             =   2700
         Width           =   840
      End
      Begin VB.CommandButton Command11 
         Caption         =   "Aplicar Filtros"
         CausesValidation=   0   'False
         Height          =   435
         Left            =   18825
         Picture         =   "frmActualizaMaterialConsumosxpieza.frx":08E6
         Style           =   1  'Graphical
         TabIndex        =   28
         Top             =   2700
         Width           =   1185
      End
      Begin VB.CommandButton Command10 
         Caption         =   "Todos"
         Height          =   240
         Left            =   4125
         TabIndex        =   27
         Top             =   225
         Width           =   990
      End
      Begin VB.CommandButton Command9 
         Caption         =   "Ninguno"
         Height          =   240
         Left            =   5175
         TabIndex        =   26
         Top             =   225
         Width           =   990
      End
      Begin VB.CommandButton Command8 
         Caption         =   "Todos"
         Height          =   240
         Left            =   9600
         TabIndex        =   25
         Top             =   225
         Width           =   990
      End
      Begin VB.CommandButton Command7 
         Caption         =   "Ninguno"
         Height          =   240
         Left            =   10650
         TabIndex        =   24
         Top             =   225
         Width           =   990
      End
      Begin VB.CommandButton Command6 
         Caption         =   "Todos"
         Height          =   240
         Left            =   13500
         TabIndex        =   23
         Top             =   225
         Width           =   990
      End
      Begin VB.CommandButton Command5 
         Caption         =   "Ninguno"
         Height          =   240
         Left            =   14550
         TabIndex        =   22
         Top             =   225
         Width           =   990
      End
      Begin VB.CommandButton Command4 
         Caption         =   "Todos"
         Height          =   240
         Left            =   18000
         TabIndex        =   21
         Top             =   225
         Width           =   990
      End
      Begin VB.CommandButton Command3 
         Caption         =   "Ninguno"
         Height          =   240
         Left            =   19050
         TabIndex        =   20
         Top             =   225
         Width           =   990
      End
      Begin VB.CommandButton Command2 
         Caption         =   "Todos"
         Height          =   240
         Left            =   1050
         TabIndex        =   19
         Top             =   225
         Width           =   990
      End
      Begin VB.CommandButton Command1 
         Caption         =   "Ninguno"
         Height          =   240
         Left            =   2100
         TabIndex        =   18
         Top             =   225
         Width           =   990
      End
      Begin FPSpreadADO.fpSpread sprEstilos 
         Height          =   2190
         Left            =   75
         TabIndex        =   12
         Top             =   450
         Width           =   3165
         _Version        =   524288
         _ExtentX        =   5583
         _ExtentY        =   3863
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
         SpreadDesigner  =   "frmActualizaMaterialConsumosxpieza.frx":115C
      End
      Begin FPSpreadADO.fpSpread sprCorridas 
         Height          =   2190
         Left            =   3225
         TabIndex        =   13
         Top             =   450
         Width           =   3165
         _Version        =   524288
         _ExtentX        =   5583
         _ExtentY        =   3863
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
         SpreadDesigner  =   "frmActualizaMaterialConsumosxpieza.frx":16BB
      End
      Begin FPSpreadADO.fpSpread sprCombinaciones 
         Height          =   2190
         Left            =   6375
         TabIndex        =   14
         Top             =   450
         Width           =   5565
         _Version        =   524288
         _ExtentX        =   9816
         _ExtentY        =   3863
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
         SpreadDesigner  =   "frmActualizaMaterialConsumosxpieza.frx":1C2C
      End
      Begin FPSpreadADO.fpSpread sprDepartamentos 
         Height          =   2190
         Left            =   11925
         TabIndex        =   15
         Top             =   450
         Width           =   3840
         _Version        =   524288
         _ExtentX        =   6773
         _ExtentY        =   3863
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
         SpreadDesigner  =   "frmActualizaMaterialConsumosxpieza.frx":218E
      End
      Begin FPSpreadADO.fpSpread sprPiezas 
         Height          =   2190
         Left            =   15750
         TabIndex        =   16
         Top             =   450
         Width           =   4515
         _Version        =   524288
         _ExtentX        =   7964
         _ExtentY        =   3863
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
         SpreadDesigner  =   "frmActualizaMaterialConsumosxpieza.frx":2702
      End
   End
   Begin VB.CommandButton btnNinguno 
      Caption         =   "Ninguno"
      Height          =   240
      Left            =   19275
      TabIndex        =   10
      Top             =   4950
      Width           =   990
   End
   Begin VB.CommandButton btnTodos 
      Caption         =   "Todos"
      Height          =   240
      Left            =   18225
      TabIndex        =   9
      Top             =   4950
      Width           =   990
   End
   Begin VB.CommandButton btnSalir 
      BackColor       =   &H00FFFFFF&
      Caption         =   "&Salir"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   1500
      Picture         =   "frmActualizaMaterialConsumosxpieza.frx":2C76
      Style           =   1  'Graphical
      TabIndex        =   8
      Top             =   0
      Width           =   735
   End
   Begin VB.CommandButton btnGuardar 
      BackColor       =   &H00FFFFFF&
      Caption         =   "&Guardar"
      CausesValidation=   0   'False
      Height          =   735
      Left            =   0
      Picture         =   "frmActualizaMaterialConsumosxpieza.frx":315E
      Style           =   1  'Graphical
      TabIndex        =   7
      Top             =   0
      Width           =   735
   End
   Begin FPSpreadADO.fpSpread sprDet 
      Height          =   3870
      Left            =   0
      TabIndex        =   6
      Top             =   5175
      Width           =   20340
      _Version        =   524288
      _ExtentX        =   35878
      _ExtentY        =   6826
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
      MaxCols         =   14
      MaxRows         =   1
      SpreadDesigner  =   "frmActualizaMaterialConsumosxpieza.frx":3749
   End
   Begin VB.TextBox txtMaterialNuevo 
      Alignment       =   2  'Center
      Height          =   315
      Left            =   8325
      TabIndex        =   3
      Top             =   1125
      Width           =   915
   End
   Begin VB.TextBox txtMaterialOrigen 
      Alignment       =   2  'Center
      Height          =   315
      Left            =   1575
      TabIndex        =   0
      Top             =   1125
      Width           =   915
   End
   Begin VB.Label lblMaterialNuevo 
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
      Height          =   195
      Left            =   9375
      TabIndex        =   5
      Top             =   1200
      Width           =   3885
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "Material nuevo:"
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
      Height          =   195
      Left            =   6900
      TabIndex        =   4
      Top             =   1185
      Width           =   1335
   End
   Begin VB.Label lblMaterialOrigen 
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
      Height          =   195
      Left            =   2550
      TabIndex        =   2
      Top             =   1180
      Width           =   4035
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "Material actual:"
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
      Height          =   195
      Left            =   150
      TabIndex        =   1
      Top             =   1180
      Width           =   1410
   End
End
Attribute VB_Name = "frmActualizaMaterialConsumosxpieza"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub btnCancelar_Click()
    On Error GoTo error
    
     Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    Dim permRevision, permLiberacion
    rs.Open "select * from usuarios where cveusuario = '" & varUsuario & "'", de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        permRevision = rs!consumosrevisados
        permLiberacion = rs!consumosliberados
    Else
        MsgBox "Error al validar los permisos del usuario. Prceso cancelado", vbCritical, "Mensaje"
        
        Exit Sub
    End If
    rs.Close
    MsgBox "Advertencia si alguno de los productos estan Revisados o Liberados no se borraran a menos que tenga los permisos correspondientes", vbInformation, "CCalzado"
    
    If MsgBox("Confirme que desea borrar los consumos.", vbQuestion + vbYesNo + vbDefaultButton2, "¡¡  C O N F I R M A C I Ó N  !!") = vbNo Then Exit Sub
    
    If Trim(txtMaterialOrigen) = "" Then MsgBox "Indique el material origen", vbCritical, "Mensaje": txtMaterialOrigen.SetFocus: Exit Sub
    'If Trim(txtMaterialNuevo) = "" Then MsgBox "Indique el material nuevo", vbCritical, "Mensaje": txtMaterialNuevo.SetFocus: Exit Sub
    
    If sprDet.MaxRows <= 0 Then MsgBox "No hay productos para actualizar", vbCritical, "Mensaje": Exit Sub
    
    Dim varTrans As Boolean
    Dim varBandera As Boolean
    
    varBandera = False
    
    Dim r As Double
    Dim varProducto As String
    Dim varDepto As String
    Dim varPieza As String
    Dim VARLIBERADO As String
    Dim VARREVISADO As String
    If MsgBox("Al borrar el consumo NO PODRA RECUPERAR INFORMACION.  Esta seguro de continuar??.", vbQuestion + vbYesNo + vbDefaultButton2, "¡¡  C O N F I R M A C I Ó N  !!") = vbNo Then Exit Sub
    de.cn.BeginTrans
    varTrans = True
    
    With sprDet
        For r = 1 To .MaxRows
            .Row = r
            .Col = 11
            If .Value = 1 Then
                varProducto = ""
                varDepto = ""
                varPieza = ""
                VARLIBERADO = ""
                VARREVISADO = ""
                .Col = 1: varProducto = Trim(.Text)
                .Col = 7: varDepto = Trim(.Text)
                .Col = 9: varPieza = Trim(.Text)
                .Col = 14: VARLIBERADO = Trim(.Text)
                .Col = 13: VARREVISADO = Trim(.Text)
                    
'                If VARLIBERADO = "NO" Then
'                    de.cn.Execute "update ConsumosXPieza set material = " & Trim(txtMaterialNuevo) & ",usuariomod=" & varUsuario & " ,fechamod='" & FechaYHoraServidor & "' where producto = " & varProducto & " and departamento= " & varDepto & " and pieza= " & varPieza & " and material = " & Trim(txtMaterialOrigen)
'                    If VARREVISADO = "SI" Then
'                        de.cn.Execute "update productos set usuarioconsrevisa= " & varUsuario & ", fecconsrevisado= '" & FechaYHoraServidor & "' where cveproducto = " & varProducto & ""
'
'                    End If
'
'                End If
                If VARLIBERADO = "NO" And VARREVISADO = "NO" Then
                    de.cn.Execute "delete ConsumosXPieza  where producto = " & varProducto & " and departamento= " & varDepto & " and pieza= " & varPieza & " and material = " & Trim(txtMaterialOrigen)
                Else
                    If VARLIBERADO = "SI" Then
                        If permLiberacion = 1 And permRevision = 1 Then
                            de.cn.Execute "delete ConsumosXPieza  where producto = " & varProducto & " and departamento= " & varDepto & " and pieza= " & varPieza & " and material = " & Trim(txtMaterialOrigen)
                            de.cn.Execute "update productos set usuarioconsrevisa= " & varUsuario & ", fecconsrevisado= '" & FechaYHoraServidor & "' where cveproducto = " & varProducto & ""
                            de.cn.Execute "update productos set usuarioconslibera= " & varUsuario & ", fecconsliberado= '" & FechaYHoraServidor & "' where cveproducto = " & varProducto & ""
                        End If
                    Else
                        If VARLIBERADO = "NO" And VARREVISADO = "SI" Then
                            If permRevision = 1 Then
                                de.cn.Execute "delete ConsumosXPieza  where producto = " & varProducto & " and departamento= " & varDepto & " and pieza= " & varPieza & " and material = " & Trim(txtMaterialOrigen)
                                de.cn.Execute "update productos set usuarioconsrevisa= " & varUsuario & ", fecconsrevisado= '" & FechaYHoraServidor & "' where cveproducto = " & varProducto & ""

                            End If
                        End If
                        
                    End If
                End If
                varBandera = True
            End If
        Next
    End With
    
    de.cn.CommitTrans
    varTrans = False
    
    If varBandera Then MsgBox "consumo eliminado correctamente", vbInformation, "Mensaje" Else MsgBox "No se indicaron productos para borrar", vbExclamation, "Mensaje"
    sprDet.MaxRows = 0
    btnMostrar_Click
    
    Exit Sub
    
error:
    If varTrans Then de.cn.RollbackTrans
    MsgBox Err.Description, vbCritical, "Error"

End Sub

Private Sub btnFilCombinacion_Click()
On Error GoTo error
    
    If Trim(txtMaterialOrigen) = "" Then MsgBox "Indique el material origen", vbCritical, "Mensaje": txtMaterialOrigen.SetFocus: Exit Sub
    'If Trim(txtMaterialNuevo) = "" Then MsgBox "Indique el material nuevo", vbCritical, "Mensaje": txtMaterialNuevo.SetFocus: Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    Dim r As Double
    
    sprDet.MaxRows = 0
    
    'sprCorridas.MaxRows = 0
    'sprCombinaciones.MaxRows = 0
    sprDepartamentos.MaxRows = 0
    sprPiezas.MaxRows = 0
    'listo los estilos
    Dim ren
    Dim VarFestilos
    VarFestilos = ""
    With sprEstilos
        For ren = 1 To .MaxRows
            .Row = ren
            .Col = 3
            If .Value = 1 Then
                .Col = 1
                VarFestilos = VarFestilos + .Text + ","
            End If
            
        Next ren
    End With
    If VarFestilos <> "" Then
        VarFestilos = VarFestilos + "9999999"
    Else
        MsgBox "Debe seleccionar al menos un estilo", vbInformation, "Error"
        Exit Sub
    End If
    
    Dim VarFCorridas
    VarFCorridas = ""
    With sprCorridas
        For ren = 1 To .MaxRows
            .Row = ren
            .Col = 3
            If .Value = 1 Then
                .Col = 1
                VarFCorridas = VarFCorridas + .Text + ","
            End If
            
        Next ren
    End With
    If VarFCorridas <> "" Then
        VarFCorridas = VarFCorridas + "9999999"
    Else
        MsgBox "Debe seleccionar al menos una corrida", vbInformation, "Error"
        Exit Sub
    End If
    
    Dim VarFCombinaciones
    VarFCombinaciones = ""
    With sprCombinaciones
        For ren = 1 To .MaxRows
            .Row = ren
            .Col = 3
            If .Value = 1 Then
                .Col = 1
                VarFCombinaciones = VarFCombinaciones + .Text + ","
            End If
            
        Next ren
    End With
    If VarFCombinaciones <> "" Then
        VarFCombinaciones = VarFCombinaciones + "9999999"
    Else
        MsgBox "Debe seleccionar al menos una combinacion", vbInformation, "Error"
        Exit Sub
    End If

    
    
    'rs.Open "select distinct c.producto, vwp.estilo, vwp.corrida, vwp.combinacion, vwp.marca, vwp.cliente " & _
        "from consumosxpieza c " & _
        "inner join  vwproductos vwp on c.producto = vwp.cveproducto " & _
        "Where c.material = " & Val(txtMaterialOrigen) & _
        " order by vwp.estilo, vwp.corrida, vwp.combinacion ", de.cn, adOpenKeyset, adLockReadOnly
        rs.Open "select distinct vwp.cveMarca,vwp.marca " & _
        "from consumosxpieza c " & _
        "inner join  vwproductos vwp on c.producto = vwp.cveproducto " & _
        "Where c.material = " & Val(txtMaterialOrigen) & " and  vwp.cveestilo in ( " & VarFestilos & ") and  vwp.cvecorrida in ( " & VarFCorridas & ") and  vwp.cveCombinacion in ( " & VarFCombinaciones & ") " & _
        " order by vwp.cveMarca ", de.cn, adOpenKeyset, adLockReadOnly

        
    If rs.RecordCount > 0 Then
        rs.MoveFirst
        
        With sprDepartamentos
            .MaxRows = rs.RecordCount
            r = 1
            
            Do While Not rs.EOF
                .Row = r
                
                .Col = 1: .Text = rs!cvemarca
                .Col = 2: .Text = rs!marca
                
                .Col = .MaxCols: .Value = 1
                
                r = r + 1
                rs.MoveNext
            Loop
        End With
    End If
    btnFilDepartamento_Click
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"


End Sub

Private Sub btnFilCorrida_Click()
    On Error GoTo error
    
    If Trim(txtMaterialOrigen) = "" Then MsgBox "Indique el material origen", vbCritical, "Mensaje": txtMaterialOrigen.SetFocus: Exit Sub
    'If Trim(txtMaterialNuevo) = "" Then MsgBox "Indique el material nuevo", vbCritical, "Mensaje": txtMaterialNuevo.SetFocus: Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    Dim r As Double
    
    sprDet.MaxRows = 0
    
    'sprCorridas.MaxRows = 0
    sprCombinaciones.MaxRows = 0
    sprDepartamentos.MaxRows = 0
    sprPiezas.MaxRows = 0
    'listo los estilos
    Dim ren
    Dim VarFestilos
    VarFestilos = ""
    With sprEstilos
        For ren = 1 To .MaxRows
            .Row = ren
            .Col = 3
            If .Value = 1 Then
                .Col = 1
                VarFestilos = VarFestilos + .Text + ","
            End If
            
        Next ren
    End With
    If VarFestilos <> "" Then
        VarFestilos = VarFestilos + "9999999"
    Else
        MsgBox "Debe seleccionar al menos un estilo", vbInformation, "Error"
        Exit Sub
    End If
    
    Dim VarFCorridas
    VarFCorridas = ""
    With sprCorridas
        For ren = 1 To .MaxRows
            .Row = ren
            .Col = 3
            If .Value = 1 Then
                .Col = 1
                VarFCorridas = VarFCorridas + .Text + ","
            End If
            
        Next ren
    End With
    If VarFCorridas <> "" Then
        VarFCorridas = VarFCorridas + "9999999"
    Else
        MsgBox "Debe seleccionar al menos una corrida", vbInformation, "Error"
        Exit Sub
    End If
    
    
    
    
    'rs.Open "select distinct c.producto, vwp.estilo, vwp.corrida, vwp.combinacion, vwp.marca, vwp.cliente " & _
        "from consumosxpieza c " & _
        "inner join  vwproductos vwp on c.producto = vwp.cveproducto " & _
        "Where c.material = " & Val(txtMaterialOrigen) & _
        " order by vwp.estilo, vwp.corrida, vwp.combinacion ", de.cn, adOpenKeyset, adLockReadOnly
        rs.Open "select distinct vwp.cvecombinacion,vwp.combinacion " & _
        "from consumosxpieza c " & _
        "inner join  vwproductos vwp on c.producto = vwp.cveproducto " & _
        "Where c.material = " & Val(txtMaterialOrigen) & " and  vwp.cveestilo in ( " & VarFestilos & ") and  vwp.cvecorrida in ( " & VarFCorridas & ") " & _
        " order by vwp.combinacion ", de.cn, adOpenKeyset, adLockReadOnly

        
    If rs.RecordCount > 0 Then
        rs.MoveFirst
        
        With sprCombinaciones
            .MaxRows = rs.RecordCount
            r = 1
            
            Do While Not rs.EOF
                .Row = r
                
                .Col = 1: .Text = rs!cvecombinacion
                .Col = 2: .Text = rs!Combinacion
                
                .Col = .MaxCols: .Value = 1
                
                r = r + 1
                rs.MoveNext
            Loop
        End With
    End If
    btnFilCombinacion_Click
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"


End Sub

Private Sub btnFilDepartamento_Click()
On Error GoTo error
    
    If Trim(txtMaterialOrigen) = "" Then MsgBox "Indique el material origen", vbCritical, "Mensaje": txtMaterialOrigen.SetFocus: Exit Sub
    'If Trim(txtMaterialNuevo) = "" Then MsgBox "Indique el material nuevo", vbCritical, "Mensaje": txtMaterialNuevo.SetFocus: Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    Dim r As Double
    
    sprDet.MaxRows = 0
    
    'sprCorridas.MaxRows = 0
    'sprCombinaciones.MaxRows = 0
    'sprDepartamentos.MaxRows = 0
    sprPiezas.MaxRows = 0
    'listo los estilos
    Dim ren
    Dim VarFestilos
    VarFestilos = ""
    With sprEstilos
        For ren = 1 To .MaxRows
            .Row = ren
            .Col = 3
            If .Value = 1 Then
                .Col = 1
                VarFestilos = VarFestilos + .Text + ","
            End If
            
        Next ren
    End With
    If VarFestilos <> "" Then
        VarFestilos = VarFestilos + "9999999"
    Else
        MsgBox "Debe seleccionar al menos un estilo", vbInformation, "Error"
        Exit Sub
    End If
    
    Dim VarFCorridas
    VarFCorridas = ""
    With sprCorridas
        For ren = 1 To .MaxRows
            .Row = ren
            .Col = 3
            If .Value = 1 Then
                .Col = 1
                VarFCorridas = VarFCorridas + .Text + ","
            End If
            
        Next ren
    End With
    If VarFCorridas <> "" Then
        VarFCorridas = VarFCorridas + "9999999"
    Else
        MsgBox "Debe seleccionar al menos una corrida", vbInformation, "Error"
        Exit Sub
    End If
    
    Dim VarFCombinaciones
    VarFCombinaciones = ""
    With sprCombinaciones
        For ren = 1 To .MaxRows
            .Row = ren
            .Col = 3
            If .Value = 1 Then
                .Col = 1
                VarFCombinaciones = VarFCombinaciones + .Text + ","
            End If
            
        Next ren
    End With
    If VarFCombinaciones <> "" Then
        VarFCombinaciones = VarFCombinaciones + "9999999"
    Else
        MsgBox "Debe seleccionar al menos una combinacion", vbInformation, "Error"
        Exit Sub
    End If

Dim VarFDepartamentos
    VarFDepartamentos = ""
    With sprDepartamentos
        For ren = 1 To .MaxRows
            .Row = ren
            .Col = 3
            If .Value = 1 Then
                .Col = 1
                VarFDepartamentos = VarFDepartamentos + .Text + ","
            End If
            
        Next ren
    End With
    If VarFDepartamentos <> "" Then
        VarFDepartamentos = VarFDepartamentos + "9999999"
    Else
        MsgBox "Debe seleccionar al menos una Marca", vbInformation, "Error"
        Exit Sub
    End If
    
    
    'rs.Open "select distinct c.producto, vwp.estilo, vwp.corrida, vwp.combinacion, vwp.marca, vwp.cliente " & _
        "from consumosxpieza c " & _
        "inner join  vwproductos vwp on c.producto = vwp.cveproducto " & _
        "Where c.material = " & Val(txtMaterialOrigen) & _
        " order by vwp.estilo, vwp.corrida, vwp.combinacion ", de.cn, adOpenKeyset, adLockReadOnly
        rs.Open "select distinct c.pieza as cvepieza,pc.pieza as DesPieza " & _
        "from consumosxpieza c " & _
        "inner join  vwproductos vwp on c.producto = vwp.cveproducto " & _
        "inner join  piezasConsumos Pc on c.pieza = pc.cvepieza " & _
        "Where c.material = " & Val(txtMaterialOrigen) & " and  vwp.cveestilo in ( " & VarFestilos & ") and  vwp.cvecorrida in ( " & VarFCorridas & ") and  vwp.cveCombinacion in ( " & VarFCombinaciones & ") and  vwp.cveMarca in ( " & VarFDepartamentos & ") " & _
        " order by pc.pieza ", de.cn, adOpenKeyset, adLockReadOnly

        
    If rs.RecordCount > 0 Then
        rs.MoveFirst
        
        With sprPiezas
            .MaxRows = rs.RecordCount
            r = 1
            
            Do While Not rs.EOF
                .Row = r
                
                .Col = 1: .Text = rs!cvepieza
                .Col = 2: .Text = rs!DesPieza
                
                .Col = .MaxCols: .Value = 1
                
                r = r + 1
                rs.MoveNext
            Loop
        End With
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"



End Sub

Private Sub btnFilEstilo_Click()
    On Error GoTo error
    
    If Trim(txtMaterialOrigen) = "" Then MsgBox "Indique el material origen", vbCritical, "Mensaje": txtMaterialOrigen.SetFocus: Exit Sub
    'If Trim(txtMaterialNuevo) = "" Then MsgBox "Indique el material nuevo", vbCritical, "Mensaje": txtMaterialNuevo.SetFocus: Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    Dim r As Double
    
    sprDet.MaxRows = 0
    
    sprCorridas.MaxRows = 0
    sprCombinaciones.MaxRows = 0
    sprDepartamentos.MaxRows = 0
    sprPiezas.MaxRows = 0
    'listo los estilos
    Dim ren
    Dim VarFestilos
    VarFestilos = ""
    For ren = 1 To sprEstilos.MaxRows
        sprEstilos.Row = ren
        sprEstilos.Col = 3
        If sprEstilos.Value = 1 Then
            sprEstilos.Col = 1
            VarFestilos = VarFestilos + sprEstilos.Text + ","
        End If
        
    Next ren
    If VarFestilos <> "" Then
        VarFestilos = VarFestilos + "9999999"
    Else
        MsgBox "Debe seleccionar al menos un estilo", vbInformation, "Error"
        Exit Sub
    End If
    'rs.Open "select distinct c.producto, vwp.estilo, vwp.corrida, vwp.combinacion, vwp.marca, vwp.cliente " & _
        "from consumosxpieza c " & _
        "inner join  vwproductos vwp on c.producto = vwp.cveproducto " & _
        "Where c.material = " & Val(txtMaterialOrigen) & _
        " order by vwp.estilo, vwp.corrida, vwp.combinacion ", de.cn, adOpenKeyset, adLockReadOnly
        rs.Open "select distinct vwp.cvecorrida,vwp.corrida " & _
        "from consumosxpieza c " & _
        "inner join  vwproductos vwp on c.producto = vwp.cveproducto " & _
        "Where c.material = " & Val(txtMaterialOrigen) & " and  vwp.cveestilo in ( " & VarFestilos & ") " & _
        " order by vwp.corrida ", de.cn, adOpenKeyset, adLockReadOnly

        
    If rs.RecordCount > 0 Then
        rs.MoveFirst
        
        With sprCorridas
            .MaxRows = rs.RecordCount
            r = 1
            
            Do While Not rs.EOF
                .Row = r
                
                .Col = 1: .Text = rs!cvecorrida
                .Col = 2: .Text = rs!Corrida
                
                .Col = .MaxCols: .Value = 1
                
                r = r + 1
                rs.MoveNext
            Loop
        End With
    End If
    btnFilCorrida_Click
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"

End Sub

Private Sub btnGuardar_Click()
    On Error GoTo error
    
     Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    Dim permRevision, permLiberacion
    rs.Open "select * from usuarios where cveusuario = '" & varUsuario & "'", de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
'        If rs!consumosrevisados <> 1 Then
'            MsgBox "Usuario sin permisos para autorizar la revisión de los consumos. Proceso cancelado", vbCritical, "Mensaje"
'            Exit Sub
'        End If
        permRevision = rs!consumosrevisados
        permLiberacion = rs!consumosliberados
    Else
        MsgBox "Error al validar los permisos del usuario. Prceso cancelado", vbCritical, "Mensaje"
        
        Exit Sub
    End If
    rs.Close
    MsgBox "Advertencia si alguno de los productos estan Revisados o Liberados no se Actualizaran a menos que tenga los permisos correspondientes", vbInformation, "CCalzado"
    
    If MsgBox("Confirme que desea actualizar los consumo.", vbQuestion + vbYesNo + vbDefaultButton2, "¡¡  C O N F I R M A C I Ó N  !!") = vbNo Then Exit Sub
    
    If Trim(txtMaterialOrigen) = "" Then MsgBox "Indique el material origen", vbCritical, "Mensaje": txtMaterialOrigen.SetFocus: Exit Sub
    If Trim(txtMaterialNuevo) = "" Then MsgBox "Indique el material nuevo", vbCritical, "Mensaje": txtMaterialNuevo.SetFocus: Exit Sub
    
    If sprDet.MaxRows <= 0 Then MsgBox "No hay productos para actualizar", vbCritical, "Mensaje": Exit Sub
    
    Dim varTrans As Boolean
    Dim varBandera As Boolean
    
    varBandera = False
    
    Dim r As Double
    Dim varProducto As String
    Dim varDepto As String
    Dim varPieza As String
    Dim VARLIBERADO As String
    Dim VARREVISADO As String
    
    de.cn.BeginTrans
    varTrans = True
    
    With sprDet
        For r = 1 To .MaxRows
            .Row = r
            .Col = 11
            If .Value = 1 Then
                varProducto = ""
                varDepto = ""
                varPieza = ""
                VARLIBERADO = ""
                VARREVISADO = ""
                .Col = 1: varProducto = Trim(.Text)
                .Col = 7: varDepto = Trim(.Text)
                .Col = 9: varPieza = Trim(.Text)
                .Col = 14: VARLIBERADO = Trim(.Text)
                .Col = 13: VARREVISADO = Trim(.Text)
                    
'                If VARLIBERADO = "NO" Then
'                    de.cn.Execute "update ConsumosXPieza set material = " & Trim(txtMaterialNuevo) & ",usuariomod=" & varUsuario & " ,fechamod='" & FechaYHoraServidor & "' where producto = " & varProducto & " and departamento= " & varDepto & " and pieza= " & varPieza & " and material = " & Trim(txtMaterialOrigen)
'                    If VARREVISADO = "SI" Then
'                        de.cn.Execute "update productos set usuarioconsrevisa= " & varUsuario & ", fecconsrevisado= '" & FechaYHoraServidor & "' where cveproducto = " & varProducto & ""
'
'                    End If
'
'                End If
                If VARLIBERADO = "NO" And VARREVISADO = "NO" Then
                    de.cn.Execute "update ConsumosXPieza set material = " & Trim(txtMaterialNuevo) & ",usuariomod=" & varUsuario & " ,fechamod='" & FechaYHoraServidor & "' where producto = " & varProducto & " and departamento= " & varDepto & " and pieza= " & varPieza & " and material = " & Trim(txtMaterialOrigen)
                Else
                    If VARLIBERADO = "SI" Then
                        If permLiberacion = 1 And permRevision = 1 Then
                            de.cn.Execute "update ConsumosXPieza set material = " & Trim(txtMaterialNuevo) & ",usuariomod=" & varUsuario & " ,fechamod='" & FechaYHoraServidor & "' where producto = " & varProducto & " and departamento= " & varDepto & " and pieza= " & varPieza & " and material = " & Trim(txtMaterialOrigen)
                            de.cn.Execute "update productos set usuarioconsrevisa= " & varUsuario & ", fecconsrevisado= '" & FechaYHoraServidor & "' where cveproducto = " & varProducto & ""
                            de.cn.Execute "update productos set usuarioconslibera= " & varUsuario & ", fecconsliberado= '" & FechaYHoraServidor & "' where cveproducto = " & varProducto & ""
                        End If
                    Else
                        If VARLIBERADO = "NO" And VARREVISADO = "SI" Then
                            If permRevision = 1 Then
                                de.cn.Execute "update ConsumosXPieza set material = " & Trim(txtMaterialNuevo) & ",usuariomod=" & varUsuario & " ,fechamod='" & FechaYHoraServidor & "' where producto = " & varProducto & " and departamento= " & varDepto & " and pieza= " & varPieza & " and material = " & Trim(txtMaterialOrigen)
                                de.cn.Execute "update productos set usuarioconsrevisa= " & varUsuario & ", fecconsrevisado= '" & FechaYHoraServidor & "' where cveproducto = " & varProducto & ""

                            End If
                        End If
                        
                    End If
                End If
                varBandera = True
            End If
        Next
    End With
    
    de.cn.CommitTrans
    varTrans = False
    
    If varBandera Then MsgBox "Datos actualizados correctamente", vbInformation, "Mensaje" Else MsgBox "No se indicaron productos para actualizar", vbExclamation, "Mensaje"
    sprDet.MaxRows = 0
    btnMostrar_Click
    
    Exit Sub
    
error:
    If varTrans Then de.cn.RollbackTrans
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnMostrar_Click()
    On Error GoTo error
    
    If Trim(txtMaterialOrigen) = "" Then MsgBox "Indique el material origen", vbCritical, "Mensaje": txtMaterialOrigen.SetFocus: Exit Sub
    'If Trim(txtMaterialNuevo) = "" Then MsgBox "Indique el material nuevo", vbCritical, "Mensaje": txtMaterialNuevo.SetFocus: Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    Dim r As Double
    
    sprDet.MaxRows = 0
    sprEstilos.MaxRows = 0
    sprCorridas.MaxRows = 0
    sprCombinaciones.MaxRows = 0
    sprDepartamentos.MaxRows = 0
    sprPiezas.MaxRows = 0
    
    'rs.Open "select distinct c.producto, vwp.estilo, vwp.corrida, vwp.combinacion, vwp.marca, vwp.cliente " & _
        "from consumosxpieza c " & _
        "inner join  vwproductos vwp on c.producto = vwp.cveproducto " & _
        "Where c.material = " & Val(txtMaterialOrigen) & _
        " order by vwp.estilo, vwp.corrida, vwp.combinacion ", de.cn, adOpenKeyset, adLockReadOnly
        rs.Open "select distinct vwp.cveestilo,vwp.estilo " & _
        "from consumosxpieza c " & _
        "inner join  vwproductos vwp on c.producto = vwp.cveproducto " & _
        "Where c.material = " & Val(txtMaterialOrigen) & _
        " order by vwp.estilo ", de.cn, adOpenKeyset, adLockReadOnly

        
    If rs.RecordCount > 0 Then
        rs.MoveFirst
        
        With sprEstilos
            .MaxRows = rs.RecordCount
            r = 1
            
            Do While Not rs.EOF
                .Row = r
                
                .Col = 1: .Text = rs!cveestilo
                .Col = 2: .Text = rs!Estilo
                
                .Col = .MaxCols: .Value = 1
                
                r = r + 1
                rs.MoveNext
            Loop
        End With
    End If
    btnFilEstilo_Click
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub btnNinguno_Click()
    Dim r As Double
    
    With sprDet
        If .MaxRows <= 0 Then Exit Sub
        
        For r = 1 To .MaxRows
            .Row = r
            .Col = 11
            .Value = 0
        Next
    End With
End Sub

Private Sub btnSalir_Click()
    Unload Me
End Sub

Private Sub btnTodos_Click()
    Dim r As Double
    
    With sprDet
        If .MaxRows <= 0 Then Exit Sub
        
        For r = 1 To .MaxRows
            .Row = r
            .Col = 11
            .Value = 1
        Next
    End With
End Sub

Private Sub Command1_Click()
 Dim r As Double
    sprDet.MaxRows = 0
    'sprEstilos.MaxRows = 0
    sprCorridas.MaxRows = 0
    sprCombinaciones.MaxRows = 0
    sprDepartamentos.MaxRows = 0
    sprPiezas.MaxRows = 0
    With sprEstilos
        If .MaxRows <= 0 Then Exit Sub
        
        For r = 1 To .MaxRows
            .Row = r
            .Col = .MaxCols
            .Value = 0
        Next
    End With
End Sub

Private Sub Command10_Click()
 Dim r As Double
    sprDet.MaxRows = 0
    
    'sprCorridas.MaxRows = 0
    sprCombinaciones.MaxRows = 0
    sprDepartamentos.MaxRows = 0
    sprPiezas.MaxRows = 0
    With sprCorridas
        If .MaxRows <= 0 Then Exit Sub
        
        For r = 1 To .MaxRows
            .Row = r
            .Col = .MaxCols
            .Value = 1
        Next
    End With
End Sub

Private Sub Command11_Click()
On Error GoTo error
    Dim StatusLiberado
    StatusLiberado = 0
    If Trim(txtMaterialOrigen) = "" Then MsgBox "Indique el material origen", vbCritical, "Mensaje": txtMaterialOrigen.SetFocus: Exit Sub
    'If Trim(txtMaterialNuevo) = "" Then MsgBox "Indique el material nuevo", vbCritical, "Mensaje": txtMaterialNuevo.SetFocus: Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    Dim r As Double
    
    sprDet.MaxRows = 0
    
    'sprCorridas.MaxRows = 0
    'sprCombinaciones.MaxRows = 0
    'sprDepartamentos.MaxRows = 0
    'sprPiezas.MaxRows = 0
    'listo los estilos
    Dim ren
    Dim VarFestilos
    VarFestilos = ""
    With sprEstilos
        For ren = 1 To .MaxRows
            .Row = ren
            .Col = 3
            If .Value = 1 Then
                .Col = 1
                VarFestilos = VarFestilos + .Text + ","
            End If
            
        Next ren
    End With
    If VarFestilos <> "" Then
        VarFestilos = VarFestilos + "9999999"
    Else
        MsgBox "Debe seleccionar al menos un estilo", vbInformation, "Error"
        Exit Sub
    End If
    Dim Filtro
    Filtro = ""
    Dim VarFCorridas
    VarFCorridas = ""
    With sprCorridas
        For ren = 1 To .MaxRows
            .Row = ren
            .Col = 3
            If .Value = 1 Then
                .Col = 1
                VarFCorridas = VarFCorridas + .Text + ","
            End If
            
        Next ren
    End With
    If VarFCorridas <> "" Then
        VarFCorridas = VarFCorridas + "9999999"
        Filtro = " and  vwp.cvecorrida in ( " & VarFCorridas & ") "
    End If
    
    Dim VarFCombinaciones
    VarFCombinaciones = ""
    With sprCombinaciones
        For ren = 1 To .MaxRows
            .Row = ren
            .Col = 3
            If .Value = 1 Then
                .Col = 1
                VarFCombinaciones = VarFCombinaciones + .Text + ","
            End If
            
        Next ren
    End With
    If VarFCombinaciones <> "" Then
        VarFCombinaciones = VarFCombinaciones + "9999999"
        Filtro = Filtro + " and  vwp.cveCombinacion in ( " & VarFCombinaciones & ")"
    End If

Dim VarFDepartamentos
    VarFDepartamentos = ""
    With sprDepartamentos
        For ren = 1 To .MaxRows
            .Row = ren
            .Col = 3
            If .Value = 1 Then
                .Col = 1
                VarFDepartamentos = VarFDepartamentos + .Text + ","
            End If
            
        Next ren
    End With
    If VarFDepartamentos <> "" Then
        VarFDepartamentos = VarFDepartamentos + "9999999"
        Filtro = Filtro + " and  vwp.cveMarca in ( " & VarFDepartamentos & ") "
    End If
    
    Dim VarFPiezas
    VarFPiezas = ""
    With sprPiezas
        For ren = 1 To .MaxRows
            .Row = ren
            .Col = 3
            If .Value = 1 Then
                .Col = 1
                VarFPiezas = VarFPiezas + .Text + ","
            End If
            
        Next ren
    End With
    If VarFPiezas <> "" Then
        VarFPiezas = VarFPiezas + "9999999"
        Filtro = Filtro + " and  c.pieza in ( " & VarFPiezas & ") "
    End If
    
    'rs.Open "select distinct c.producto, vwp.estilo, vwp.corrida, vwp.combinacion, vwp.marca, vwp.cliente " & _
        "from consumosxpieza c " & _
        "inner join  vwproductos vwp on c.producto = vwp.cveproducto " & _
        "Where c.material = " & Val(txtMaterialOrigen) & _
        " order by vwp.estilo, vwp.corrida, vwp.combinacion ", de.cn, adOpenKeyset, adLockReadOnly
        rs.Open "select distinct c.producto, vwp.estilo, vwp.corrida, vwp.combinacion, vwp.marca, vwp.cliente,c.departamento as cveDepartamento , d.departamento as DesDepto,c.pieza as cvePieza,pc.pieza as DesPieza ,c.Material,vwp.consumosliberados,vwp.consumosrevisados " & _
        " from consumosxpieza c " & _
        "inner join  vwproductos vwp on c.producto = vwp.cveproducto " & _
        "inner join  deptosProd d on c.departamento = d.cvedepartamento " & _
        "inner join  piezasConsumos Pc on c.pieza = pc.cvepieza " & _
        "Where c.material = " & Val(txtMaterialOrigen) & " and  vwp.cveestilo in ( " & VarFestilos & ")   " & Filtro & " " & _
        " order by vwp.estilo, vwp.corrida, vwp.combinacion, vwp.marca, vwp.cliente,c.departamento,c.pieza ", de.cn, adOpenKeyset, adLockReadOnly

        
    If rs.RecordCount > 0 Then
        rs.MoveFirst
        
        With sprDet
            .MaxRows = rs.RecordCount
            r = 1
            
            Do While Not rs.EOF
                .Row = r
                
                .Col = 1: .Text = rs!producto
                .Col = 2: .Text = rs!Estilo
                .Col = 3: .Text = rs!Corrida
                .Col = 4: .Text = rs!Combinacion
                .Col = 5: .Text = rs!marca
                .Col = 6: .Text = rs!cliente
                .Col = 7: .Text = rs!cvedepartamento
                .Col = 8: .Text = rs!DesDepto
                .Col = 9: .Text = rs!cvepieza
                .Col = 10: .Text = rs!DesPieza
                .Col = 11: .Value = 0
                .Col = 12: .Text = rs!Material
                
                
                '*****************************************
                Dim c
                If rs!consumosrevisados = 1 Then
                    .Col = 13: .Text = "SI"
                    For c = 1 To .MaxCols   ' COLUMNAS
                        .Col = c
                        
                        .BackColor = RGB(245, 208, 51)       ' naranja claro otro
                        .BackColorStyle = BackColorStyleOverVertGridOnly
                        .BackColorStyle = BackColorStyleUnderGrid
                    Next
                Else
                    .Col = 13: .Text = "NO"
                End If
                
                
                If rs!consumosliberados = 1 Then
                    StatusLiberado = 1
                    .Col = 14: .Text = "SI"
                    For c = 1 To .MaxCols   ' COLUMNAS
                        .Col = c
                        
                        .BackColor = RGB(87, 166, 57)   ' azil claro
                        .BackColorStyle = BackColorStyleOverVertGridOnly
                        .BackColorStyle = BackColorStyleUnderGrid
                    Next
                Else
                    .Col = 14: .Text = "NO"
                End If
                
                
                
                '****************************************
                
                
                
                r = r + 1
                rs.MoveNext
            Loop
        End With
    End If
    If StatusLiberado = 1 Then
        MsgBox "EXISTEN PRODUCTOS QUE ESTAN LIBERADOS POR LO QUE NO PODRAN SER ACTUALIZADOS. !!! ", vbInformation, "A L E R T A"
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"




End Sub

Private Sub Command2_Click()
 Dim r As Double
    sprDet.MaxRows = 0
    'sprEstilos.MaxRows = 0
    sprCorridas.MaxRows = 0
    sprCombinaciones.MaxRows = 0
    sprDepartamentos.MaxRows = 0
    sprPiezas.MaxRows = 0
    With sprEstilos
        If .MaxRows <= 0 Then Exit Sub
        
        For r = 1 To .MaxRows
            .Row = r
            .Col = .MaxCols
            .Value = 1
        Next
    End With
End Sub

Private Sub Command3_Click()
 Dim r As Double
    sprDet.MaxRows = 0
    With sprPiezas
        If .MaxRows <= 0 Then Exit Sub
        
        For r = 1 To .MaxRows
            .Row = r
            .Col = .MaxCols
            .Value = 0
        Next
    End With
End Sub

Private Sub Command4_Click()
 Dim r As Double
    sprDet.MaxRows = 0
    With sprPiezas
        If .MaxRows <= 0 Then Exit Sub
        
        For r = 1 To .MaxRows
            .Row = r
            .Col = .MaxCols
            .Value = 1
        Next
    End With
End Sub

Private Sub Command5_Click()
 Dim r As Double
    sprDet.MaxRows = 0
    
    'sprCorridas.MaxRows = 0
    'sprCombinaciones.MaxRows = 0
    'sprDepartamentos.MaxRows = 0
    sprPiezas.MaxRows = 0
    With sprDepartamentos
        If .MaxRows <= 0 Then Exit Sub
        
        For r = 1 To .MaxRows
            .Row = r
            .Col = .MaxCols
            .Value = 0
        Next
    End With
End Sub

Private Sub Command6_Click()
 Dim r As Double
    sprDet.MaxRows = 0
    
    'sprCorridas.MaxRows = 0
    'sprCombinaciones.MaxRows = 0
    'sprDepartamentos.MaxRows = 0
    sprPiezas.MaxRows = 0
    With sprDepartamentos
        If .MaxRows <= 0 Then Exit Sub
        
        For r = 1 To .MaxRows
            .Row = r
            .Col = .MaxCols
            .Value = 1
        Next
    End With
End Sub

Private Sub Command7_Click()
 Dim r As Double
    sprDet.MaxRows = 0
    
    'sprCorridas.MaxRows = 0
    'sprCombinaciones.MaxRows = 0
    sprDepartamentos.MaxRows = 0
    sprPiezas.MaxRows = 0
    With sprCombinaciones
        If .MaxRows <= 0 Then Exit Sub
        
        For r = 1 To .MaxRows
            .Row = r
            .Col = .MaxCols
            .Value = 0
        Next
    End With
End Sub

Private Sub Command8_Click()
 Dim r As Double
    sprDet.MaxRows = 0
    
    'sprCorridas.MaxRows = 0
    'sprCombinaciones.MaxRows = 0
    sprDepartamentos.MaxRows = 0
    sprPiezas.MaxRows = 0
    With sprCombinaciones
        If .MaxRows <= 0 Then Exit Sub
        
        For r = 1 To .MaxRows
            .Row = r
            .Col = .MaxCols
            .Value = 1
        Next
    End With
End Sub

Private Sub Command9_Click()
 Dim r As Double
    sprDet.MaxRows = 0
    
    'sprCorridas.MaxRows = 0
    sprCombinaciones.MaxRows = 0
    sprDepartamentos.MaxRows = 0
    sprPiezas.MaxRows = 0
    With sprCorridas
        If .MaxRows <= 0 Then Exit Sub
        
        For r = 1 To .MaxRows
            .Row = r
            .Col = .MaxCols
            .Value = 0
        Next
    End With
End Sub

Private Sub Form_Resize()
    On Error Resume Next
    'sprDet.Width = Me.Width - 800
    'sprDet.Height = Me.Height - 7000
End Sub

Private Sub fpSpread1_Advance(ByVal AdvanceNext As Boolean)

End Sub

Private Sub fpSpread1_DataColConfig(ByVal Col As Long, ByVal DataField As String, ByVal DataType As Integer)

End Sub

Private Sub sprCombinaciones_Click(ByVal Col As Long, ByVal Row As Long)
If Col = 3 Then
    sprDet.MaxRows = 0
    'sprEstilos.MaxRows = 0
    'sprCorridas.MaxRows = 0
    'sprCombinaciones.MaxRows = 0
    sprDepartamentos.MaxRows = 0
    sprPiezas.MaxRows = 0
End If
End Sub

Private Sub sprCorridas_Click(ByVal Col As Long, ByVal Row As Long)
If Col = 3 Then
    sprDet.MaxRows = 0
    'sprEstilos.MaxRows = 0
    'sprCorridas.MaxRows = 0
    sprCombinaciones.MaxRows = 0
    sprDepartamentos.MaxRows = 0
    sprPiezas.MaxRows = 0
End If
End Sub

Private Sub sprDepartamentos_Click(ByVal Col As Long, ByVal Row As Long)
If Col = 3 Then
    sprDet.MaxRows = 0
    'sprEstilos.MaxRows = 0
    'sprCorridas.MaxRows = 0
    'sprCombinaciones.MaxRows = 0
    'sprDepartamentos.MaxRows = 0
    sprPiezas.MaxRows = 0
End If
End Sub

Private Sub sprEstilos_Click(ByVal Col As Long, ByVal Row As Long)
If Col = 3 Then
    sprDet.MaxRows = 0
    'sprEstilos.MaxRows = 0
    sprCorridas.MaxRows = 0
    sprCombinaciones.MaxRows = 0
    sprDepartamentos.MaxRows = 0
    sprPiezas.MaxRows = 0
End If
End Sub

Private Sub sprPiezas_Click(ByVal Col As Long, ByVal Row As Long)
If Col = 3 Then
    sprDet.MaxRows = 0
    'sprEstilos.MaxRows = 0
    'sprCorridas.MaxRows = 0
    'sprCombinaciones.MaxRows = 0
    'sprDepartamentos.MaxRows = 0
    'sprPiezas.MaxRows = 0
End If
End Sub

Private Sub txtMaterialNuevo_Change()
    lblMaterialNuevo = ""
    sprDet.MaxRows = 0
End Sub

Private Sub txtMaterialNuevo_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    
    If KeyAscii = 13 Then
        If Trim(txtMaterialNuevo) = "" Then
            varAyudaCatalogo = "Materiales"
            frmAyudaCatalogos.Show 1
            
            txtMaterialNuevo = varcveAyuda
        End If
        
        txtMaterialNuevo_Validate True
        btnMostrar.SetFocus
        Exit Sub
    End If
    
    ValidaSoloEntero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtMaterialNuevo_Validate(Cancel As Boolean)
    On Error GoTo error
    If Trim(txtMaterialNuevo) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select * from materiales where cvematerial = " & Val(txtMaterialNuevo), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        If rs!descontinuado = 1 Then
            MsgBox " No puede elegir materiales descontinuados ", vbInformation, "Error"
            txtMaterialNuevo = ""
            lblMaterialNuevo = ""
            Exit Sub
        End If
        If rs!clasemat <> 1 Then
            MsgBox "El Material no es directo. NO PUEDE SER UTILIZADO PARA CONSUMOS.", vbInformation, "CCalzado"
            txtMaterialNuevo = ""
            lblMaterialNuevo = ""
            Exit Sub
        End If
        txtMaterialNuevo = rs!cvematerial
        lblMaterialNuevo = rs!Material
    Else
        MsgBox "No existe material con la clave indicada", vbCritical, "Mensaje"
        txtMaterialNuevo = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtMaterialOrigen_Change()
    lblMaterialOrigen = ""
    sprDet.MaxRows = 0
    sprEstilos.MaxRows = 0
    sprCorridas.MaxRows = 0
    sprCombinaciones.MaxRows = 0
    sprDepartamentos.MaxRows = 0
    sprPiezas.MaxRows = 0
End Sub

Private Sub txtMaterialOrigen_KeyPress(KeyAscii As Integer)
    On Error GoTo error
    If KeyAscii = 13 Then
        If Trim(txtMaterialOrigen) = "" Then
            varAyudaCatalogo = "Materiales"
            frmAyudaCatalogos.Show 1
            
            txtMaterialOrigen = varcveAyuda
        End If
        
        txtMaterialOrigen_Validate True
        txtMaterialNuevo.SetFocus
        Exit Sub
    End If
    
    ValidaSoloEntero KeyAscii
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub

Private Sub txtMaterialOrigen_Validate(Cancel As Boolean)
    On Error GoTo error
    If Trim(txtMaterialOrigen) = "" Then Exit Sub
    
    Dim rs As ADODB.Recordset
    Set rs = New ADODB.Recordset
    
    rs.Open "select * from materiales where cvematerial = " & Val(txtMaterialOrigen), de.cn, adOpenKeyset, adLockReadOnly
    If rs.RecordCount > 0 Then
        If rs!clasemat <> 1 Then
            MsgBox "El Material no es directo. NO PUEDE SER UTILIZADO PARA CONSUMOS.", vbInformation, "CCalzado"
            txtMaterialOrigen = ""
            lblMaterialOrigen = ""
            Exit Sub
        End If
        txtMaterialOrigen = rs!cvematerial
        lblMaterialOrigen = rs!Material
    Else
        MsgBox "No existe material con la clave indicada", vbCritical, "Mensaje"
        txtMaterialOrigen = ""
    End If
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub
