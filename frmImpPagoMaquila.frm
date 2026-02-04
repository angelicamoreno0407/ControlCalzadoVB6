VERSION 5.00
Object = "{F856EC8B-F03C-4515-BDC6-64CBD617566A}#8.0#0"; "fpSPR80.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmImpPagoMaquila 
   BackColor       =   &H00BF6624&
   Caption         =   "Imprime Reporte de Pago de Maquilas"
   ClientHeight    =   7650
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   17595
   LinkTopic       =   "Form1"
   ScaleHeight     =   7650
   ScaleWidth      =   17595
   StartUpPosition =   3  'Windows Default
   Begin MSComCtl2.DTPicker dtpFechaCorte 
      Height          =   315
      Left            =   1650
      TabIndex        =   23
      Top             =   1575
      Width           =   1365
      _ExtentX        =   2408
      _ExtentY        =   556
      _Version        =   393216
      Format          =   70713345
      CurrentDate     =   45461
   End
   Begin VB.Frame Frame3 
      BackColor       =   &H00BF6624&
      Height          =   1815
      Left            =   5775
      TabIndex        =   12
      Top             =   75
      Width           =   3990
      Begin VB.TextBox txtSemana 
         Enabled         =   0   'False
         Height          =   285
         Left            =   2250
         TabIndex        =   16
         Top             =   1350
         Width           =   1590
      End
      Begin VB.TextBox txtaño 
         Enabled         =   0   'False
         Height          =   315
         Left            =   2250
         TabIndex        =   15
         Top             =   975
         Width           =   1590
      End
      Begin VB.OptionButton optPendiente 
         BackColor       =   &H00BF6624&
         Caption         =   "Pendiente de Pago"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   300
         TabIndex        =   14
         Top             =   375
         Value           =   -1  'True
         Width           =   2490
      End
      Begin VB.OptionButton optPagado 
         BackColor       =   &H00BF6624&
         Caption         =   "Pagado"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   300
         TabIndex        =   13
         Top             =   900
         Width           =   1140
      End
      Begin VB.Label Label3 
         BackStyle       =   0  'Transparent
         Caption         =   "Sem:"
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
         Height          =   315
         Left            =   1800
         TabIndex        =   18
         Top             =   1425
         Width           =   420
      End
      Begin VB.Label Label1 
         BackStyle       =   0  'Transparent
         Caption         =   "Año:"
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
         Height          =   315
         Left            =   1800
         TabIndex        =   17
         Top             =   1050
         Width           =   480
      End
   End
   Begin VB.Frame Frame2 
      BackColor       =   &H00BF6624&
      Height          =   1815
      Left            =   12075
      TabIndex        =   8
      Top             =   75
      Width           =   4065
      Begin VB.CommandButton btnImprimir 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Imprimir"
         CausesValidation=   0   'False
         Height          =   735
         Left            =   2850
         MaskColor       =   &H8000000D&
         Picture         =   "frmImpPagoMaquila.frx":0000
         Style           =   1  'Graphical
         TabIndex        =   11
         ToolTipText     =   "Imprimir"
         Top             =   450
         Width           =   735
      End
      Begin VB.OptionButton optPantalla 
         BackColor       =   &H00BF6624&
         Caption         =   "Consulta Pantalla"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   375
         TabIndex        =   10
         Top             =   375
         Value           =   -1  'True
         Width           =   2340
      End
      Begin VB.OptionButton optReporte 
         BackColor       =   &H00BF6624&
         Caption         =   "Reporte"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   375
         TabIndex        =   9
         Top             =   825
         Width           =   2340
      End
   End
   Begin FPSpreadADO.fpSpread sprDet 
      Height          =   5115
      Left            =   300
      TabIndex        =   7
      Top             =   2250
      Width           =   12540
      _Version        =   524288
      _ExtentX        =   22119
      _ExtentY        =   9022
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
      MaxCols         =   12
      SpreadDesigner  =   "frmImpPagoMaquila.frx":08CA
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00BF6624&
      Height          =   1815
      Left            =   9900
      TabIndex        =   4
      Top             =   75
      Width           =   1965
      Begin VB.OptionButton optResumen 
         BackColor       =   &H00BF6624&
         Caption         =   "Resumido"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   300
         TabIndex        =   6
         Top             =   975
         Width           =   1440
      End
      Begin VB.OptionButton optDetalle 
         BackColor       =   &H00BF6624&
         Caption         =   "Detallado"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   315
         Left            =   300
         TabIndex        =   5
         Top             =   375
         Value           =   -1  'True
         Width           =   1440
      End
   End
   Begin VB.ComboBox cboBandas 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000000FF&
      Height          =   315
      Left            =   390
      TabIndex        =   1
      Top             =   1035
      Width           =   4575
   End
   Begin VB.ComboBox cboProcesos 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000000FF&
      Height          =   315
      Left            =   375
      TabIndex        =   0
      Top             =   375
      Width           =   4575
   End
   Begin VB.Label Label6 
      BackStyle       =   0  'Transparent
      Caption         =   "Fecha Corte:"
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
      Height          =   315
      Left            =   375
      TabIndex        =   24
      Top             =   1650
      Width           =   1155
   End
   Begin VB.Label lblpago 
      Alignment       =   2  'Center
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   13725
      TabIndex        =   22
      Top             =   4425
      Width           =   2640
   End
   Begin VB.Label Label5 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      BorderStyle     =   1  'Fixed Single
      Caption         =   "A Pagar:"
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
      Height          =   390
      Left            =   13725
      TabIndex        =   21
      Top             =   3975
      Width           =   2640
   End
   Begin VB.Label lblPares 
      Alignment       =   2  'Center
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   13650
      TabIndex        =   20
      Top             =   2850
      Width           =   2640
   End
   Begin VB.Label Label4 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      BorderStyle     =   1  'Fixed Single
      Caption         =   "Pares:"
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
      Height          =   390
      Left            =   13650
      TabIndex        =   19
      Top             =   2400
      Width           =   2640
   End
   Begin VB.Label lblEtiqBandas 
      BackStyle       =   0  'Transparent
      Caption         =   "Bandas:"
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
      Height          =   315
      Left            =   390
      TabIndex        =   3
      Top             =   795
      Width           =   1155
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "Proceso:"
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
      Height          =   315
      Left            =   375
      TabIndex        =   2
      Top             =   75
      Width           =   1155
   End
End
Attribute VB_Name = "frmImpPagoMaquila"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub btnImprimir_Click()
Dim rs As adodb.Recordset
Set rs = New adodb.Recordset
Dim varCveProceso
Dim varcveBandaprod
Dim fil
Dim SumaPares
Dim sumaPago
SumaPares = 0
sumaPago = 0
lblPares = Format(SumaPares, "###,###,##0")
lblpago = Format(sumaPago, "###,###,##0.00")

limpiatitulos
If cboProcesos.ItemData(cboProcesos.ListIndex) = 0 Then
    fil = ""
Else
    fil = " where cveProceso= " & cboProcesos.ItemData(cboProcesos.ListIndex) & ""
End If

If cboBandas.Text = "" Or cboBandas.Text = "TODAS" Then
    fil = fil + ""
Else
    fil = fil + " and cvebandaprod=" & cboBandas.ItemData(cboBandas.ListIndex) & " "
End If

If optPagado Then
    If Trim(txtAño) = "" Or Trim(txtSemana) = "" Then
        MsgBox "Indique año y semana", vbInformation, "CCalzado"
        Exit Sub
    End If
fil = fil + "and año= " & txtAño & " and semana= " & txtSemana & ""


End If
 Dim i

If optPendiente Then
    If optDetalle Then
        If optPantalla Then
            TitulosDetalle
            rs.Open "Select * from vwLotesPendientespagomaquilaconprecio " & fil & " and fechaavance<='" & FechaFormatoSQL(dtpFechaCorte) & "'  order by cveproceso,cvebandaprod,lote", de.cn, adOpenKeyset, adLockReadOnly
            sprDet.MaxRows = 0
            If rs.RecordCount > 0 Then
               
                sprDet.MaxRows = rs.RecordCount
                For i = 1 To rs.RecordCount
                    sprDet.Row = i
                    sprDet.Col = 1
                    sprDet.Text = Val(rs!LOTE)
                    sprDet.Col = 2
                    sprDet.Text = Val(rs!cveproceso)
                    sprDet.Col = 3
                    sprDet.Text = rs!proceso
                    sprDet.Col = 4
                    sprDet.Text = Val(rs!cveBandaProd)
                    sprDet.Col = 5
                    sprDet.Text = rs!banda
                    sprDet.Col = 6
                    sprDet.Text = Val(rs!cveestilo)
                    sprDet.Col = 7
                    sprDet.Text = rs!Estilo
                    sprDet.Col = 8
                    sprDet.Text = rs!HoraAvance
                    sprDet.Col = 9
                    sprDet.TypeHAlign = TypeHAlignRight
                    SumaPares = SumaPares + rs!totprsren
                    sprDet.Text = Val(rs!totprsren)
                    sprDet.Col = 10
                    sprDet.TypeHAlign = TypeHAlignRight
                    sprDet.Text = Format(rs!Precio, "###,###,##0.00")
                    sprDet.Col = 11
                    sprDet.TypeHAlign = TypeHAlignRight
                    sumaPago = sumaPago + rs!totalpagar
                    sprDet.Text = Format(rs!totalpagar, "###,###,##0.00")
                    
                    rs.MoveNext
                Next i
                lblPares = Format(SumaPares, "###,###,##0")
                lblpago = Format(sumaPago, "###,###,##0.00")
            Else
                MsgBox "No hay datos", vbInformation, "CCalzado"
                Exit Sub
            End If
        
        Else
        
           'aqui reporte
           arPagoMaquila.lblBanda = cboBandas.Text
           arPagoMaquila.lblProceso = cboProcesos.Text
           arPagoMaquila.lblcorte = "Corte: " & dtpFechaCorte.Value & ""
           arPagoMaquila.DataControl1.ConnectionString = de.cn.ConnectionString
           arPagoMaquila.DataControl1.Source = "Select * from vwLotesPendientespagomaquilaconprecio " & fil & " and fechaavance<='" & FechaFormatoSQL(dtpFechaCorte) & "'  order by cveproceso,cvebandaprod,lote"
            arPagoMaquila.Show
        End If
    
    Else
        If optPantalla Then
            TitulosResumen
            'rs.Open "Select * from vwLotesPendientespagomaquilaconprecio " & fil & " order by cveproceso,cvebandaprod,lote", de.cn, adOpenKeyset, adLockReadOnly
            rs.Open "SELECT cveProceso,Proceso,cveBandaProd,Banda,sum(TotPrsRen) as totPrsRen,sum(TotalPagar) as Totalpagar FROM vwLotesPendientesPagoMaquilaconPrecio " & fil & " and fechaavance<='" & FechaFormatoSQL(dtpFechaCorte) & "' group by  cveProceso ,Proceso,cveBandaProd,Banda order by cveproceso,cvebandaprod", de.cn, adOpenKeyset, adLockReadOnly
            sprDet.MaxRows = 0
            If rs.RecordCount > 0 Then
                
                sprDet.MaxRows = rs.RecordCount
                For i = 1 To rs.RecordCount
                    sprDet.Row = i
                    
                    sprDet.Col = 1
                    sprDet.Text = Val(rs!cveproceso)
                    sprDet.Col = 2
                    sprDet.Text = rs!proceso
                    sprDet.Col = 3
                    sprDet.Text = Val(rs!cveBandaProd)
                    sprDet.Col = 4
                    sprDet.Text = rs!banda
                    sprDet.Col = 5
                    
                   sprDet.TypeHAlign = TypeHAlignRight
                   SumaPares = SumaPares + rs!totprsren
                    sprDet.Text = Val(rs!totprsren)
                    
                    sprDet.Col = 6
                    sprDet.TypeHAlign = TypeHAlignRight
                    sumaPago = sumaPago + rs!totalpagar
                    sprDet.Text = Format(rs!totalpagar, "###,###,##0.00")
                    
                    rs.MoveNext
                Next i
                lblPares = Format(SumaPares, "###,###,##0")
                lblpago = Format(sumaPago, "###,###,##0.00")

            Else
                MsgBox "No hay datos", vbInformation, "CCalzado"
                Exit Sub
            End If
        
        Else
            arPagoMaquilaResumen.lblBanda = cboBandas.Text
           arPagoMaquilaResumen.lblProceso = cboProcesos.Text
           arPagoMaquilaResumen.lblcorte = "Corte: " & dtpFechaCorte.Value & ""
           arPagoMaquilaResumen.DataControl1.ConnectionString = de.cn.ConnectionString
           arPagoMaquilaResumen.DataControl1.Source = "SELECT cveProceso,Proceso,cveBandaProd,Banda,sum(TotPrsRen) as totPrsRen,sum(TotalPagar) as Totalpagar FROM vwLotesPendientesPagoMaquilaconPrecio " & fil & " and fechaavance<='" & FechaFormatoSQL(dtpFechaCorte) & "' group by  cveProceso ,Proceso,cveBandaProd,Banda order by cveproceso,cvebandaprod"
            arPagoMaquilaResumen.Show
        End If
        
    End If
End If


If optPagado Then
    If optDetalle Then
        If optPantalla Then
            TitulosDetalle
            rs.Open "Select * from vwLotesPagadosMaquila " & fil & " order by cveproceso,cvebandaprod,lote", de.cn, adOpenKeyset, adLockReadOnly
            sprDet.MaxRows = 0
            If rs.RecordCount > 0 Then
               
                sprDet.MaxRows = rs.RecordCount
                For i = 1 To rs.RecordCount
                    sprDet.Row = i
                    sprDet.Col = 1
                    sprDet.Text = Val(rs!LOTE)
                    sprDet.Col = 2
                    sprDet.Text = Val(rs!cveproceso)
                    sprDet.Col = 3
                    sprDet.Text = rs!proceso
                    sprDet.Col = 4
                    sprDet.Text = Val(rs!cveBandaProd)
                    sprDet.Col = 5
                    sprDet.Text = rs!banda
                    sprDet.Col = 6
                    sprDet.Text = Val(rs!cveestilo)
                    sprDet.Col = 7
                    sprDet.Text = rs!Estilo
                    sprDet.Col = 8
                    sprDet.Text = rs!HoraAvance
                    sprDet.Col = 9
                    sprDet.TypeHAlign = TypeHAlignRight
                    SumaPares = SumaPares + rs!totprsren
                    sprDet.Text = Val(rs!totprsren)
                    sprDet.Col = 10
                    sprDet.TypeHAlign = TypeHAlignRight
                    sprDet.Text = Format(rs!Precio, "###,###,##0.00")
                    sprDet.Col = 11
                    sprDet.TypeHAlign = TypeHAlignRight
                    sumaPago = sumaPago + rs!totalpagar
                    sprDet.Text = Format(rs!totalpagar, "###,###,##0.00")
                    
                    rs.MoveNext
                Next i
                lblPares = Format(SumaPares, "###,###,##0")
                lblpago = Format(sumaPago, "###,###,##0.00")
            Else
                MsgBox "No hay datos", vbInformation, "CCalzado"
                Exit Sub
            End If
        
        Else
        
           'aqui reporte
           If optPagado Then
                arPagoMaquila.lblaño1.Visible = True
                arPagoMaquila.lblaño2.Visible = True
                arPagoMaquila.lblaño2.Caption = txtAño
                arPagoMaquila.lblsem1.Visible = True
                arPagoMaquila.lblsem2.Visible = True
                arPagoMaquila.lblsem2.Caption = txtSemana
                arPagoMaquila.Label13.Caption = "F. Cierre"
            End If
           arPagoMaquila.lblBanda = cboBandas.Text
           arPagoMaquila.lblProceso = cboProcesos.Text
           arPagoMaquila.DataControl1.ConnectionString = de.cn.ConnectionString
           arPagoMaquila.DataControl1.Source = "Select * from vwLotespagadosmaquila " & fil & " order by cveproceso,cvebandaprod,lote"
            arPagoMaquila.Show
        End If
    
    Else
        If optPantalla Then
            TitulosResumen
            'rs.Open "Select * from vwLotesPendientespagomaquilaconprecio " & fil & " order by cveproceso,cvebandaprod,lote", de.cn, adOpenKeyset, adLockReadOnly
            rs.Open "SELECT cveProceso,Proceso,cveBandaProd,Banda,sum(TotPrsRen) as totPrsRen,sum(TotalPagar) as Totalpagar FROM vwLotesPagadosMaquila " & fil & " group by  cveProceso ,Proceso,cveBandaProd,Banda order by cveproceso,cvebandaprod", de.cn, adOpenKeyset, adLockReadOnly
            sprDet.MaxRows = 0
            If rs.RecordCount > 0 Then
                
                sprDet.MaxRows = rs.RecordCount
                For i = 1 To rs.RecordCount
                    sprDet.Row = i
                    
                    sprDet.Col = 1
                    sprDet.Text = Val(rs!cveproceso)
                    sprDet.Col = 2
                    sprDet.Text = rs!proceso
                    sprDet.Col = 3
                    sprDet.Text = Val(rs!cveBandaProd)
                    sprDet.Col = 4
                    sprDet.Text = rs!banda
                    sprDet.Col = 5
                    
                   sprDet.TypeHAlign = TypeHAlignRight
                   SumaPares = SumaPares + rs!totprsren
                    sprDet.Text = Val(rs!totprsren)
                    
                    sprDet.Col = 6
                    sprDet.TypeHAlign = TypeHAlignRight
                    sumaPago = sumaPago + rs!totalpagar
                    sprDet.Text = Format(rs!totalpagar, "###,###,##0.00")
                    
                    rs.MoveNext
                Next i
                lblPares = Format(SumaPares, "###,###,##0")
                lblpago = Format(sumaPago, "###,###,##0.00")

            Else
                MsgBox "No hay datos", vbInformation, "CCalzado"
                Exit Sub
            End If
        
        Else
            If optPagado Then
                arPagoMaquilaResumen.lblaño1.Visible = True
                arPagoMaquilaResumen.lblaño2.Visible = True
                arPagoMaquilaResumen.lblaño2.Caption = txtAño
                arPagoMaquilaResumen.lblsem1.Visible = True
                arPagoMaquilaResumen.lblsem2.Visible = True
                arPagoMaquilaResumen.lblsem2.Caption = txtSemana
                arPagoMaquilaResumen.lblcierre1.Visible = True
                arPagoMaquilaResumen.lblcierre2.Visible = True
              
            End If
            arPagoMaquilaResumen.lblBanda = cboBandas.Text
           arPagoMaquilaResumen.lblProceso = cboProcesos.Text
           arPagoMaquilaResumen.DataControl1.ConnectionString = de.cn.ConnectionString
           arPagoMaquilaResumen.DataControl1.Source = "SELECT cveProceso,Proceso,cveBandaProd,Banda,sum(TotPrsRen) as totPrsRen,sum(TotalPagar) as Totalpagar,horaavance FROM vwLotesPagadosMaquila " & fil & " group by  cveProceso ,Proceso,cveBandaProd,Banda,horaavance order by cveproceso,cvebandaprod"
            arPagoMaquilaResumen.Show
        End If
        
    End If
End If




End Sub

Private Sub cboProcesos_Click()
    On Error GoTo error
    
    Dim rsBus As adodb.Recordset
    Set rsBus = New adodb.Recordset
    
    Dim Dpto
    
    rsBus.Open "Select * from procesosprod where cveproceso=" & cboProcesos.ItemData(cboProcesos.ListIndex) & "", de.cn, adOpenKeyset, adLockReadOnly
    If rsBus.RecordCount = 0 Then
        Dpto = 0
    Else
        Dpto = rsBus!cvedepartamento
    End If
    
    lblDepartamento = cboProcesos.Text
    Set rsBus = New adodb.Recordset

    rsBus.Open "select * from bandasProd where cvedepartamento= " & Dpto & " and pagaMaquila= 1 order by cvebandaprod ", de.cn, adOpenKeyset, adLockReadOnly
    cboBandas.Clear
       
    With cboBandas
        If rsBus.RecordCount > 0 Then
            rsBus.MoveFirst
            Do While Not rsBus.EOF
                If Not IsNull(rsBus!banda) Then .AddItem rsBus!banda Else .AddItem " "
                .ItemData(.NewIndex) = rsBus!cveBandaProd
                rsBus.MoveNext
            Loop
             With cboBandas
        .AddItem "TODAS"
        .ItemData(.NewIndex) = 0
       .ListIndex = 0
      End With
           cboBandas.ListIndex = 0
        End If

    End With
    
    Exit Sub
    
error:
    MsgBox Err.Description, vbCritical, "Error"
End Sub



Private Sub Form_Load()
sprDet.MaxRows = 0
llenaProcesos
dtpFechaCorte = Date
End Sub
Private Sub llenaProcesos()
    Dim rs As adodb.Recordset
    Set rs = New adodb.Recordset
    rs.Open "select * from procesosProd where cveproceso in (select distinct cveproceso from listaPreciosMaq) order by cveproceso ", de.cn, adOpenKeyset, adLockReadOnly
    cboProcesos.Clear
   
    With cboProcesos
        '.AddItem "TODOS"
        '.ItemData(.NewIndex) = 0
        
        If rs.RecordCount > 0 Then
            rs.MoveFirst
            Do While Not rs.EOF
                If Not IsNull(rs!proceso) Then .AddItem rs!proceso Else .AddItem " "
                .ItemData(.NewIndex) = rs!cveproceso
                rs.MoveNext
            Loop
            
            cboProcesos.ListIndex = 0
        End If
    End With
End Sub

Private Sub limpiatitulos()
    Dim i
    sprDet.Row = 0
    For i = 1 To sprDet.MaxCols
        sprDet.Col = i
        sprDet.Text = " "
    Next i
End Sub
Private Sub TitulosDetalle()
sprDet.Row = 0
sprDet.Col = 1
sprDet.Text = "Lote"
sprDet.Col = 2
sprDet.Text = "cveP"
sprDet.Col = 3
sprDet.Text = "Proceso"
sprDet.Col = 4
sprDet.Text = "cveB"
sprDet.Col = 5
sprDet.Text = "Banda"
sprDet.Col = 6
sprDet.Text = "cveE"
sprDet.Col = 7
sprDet.Text = "Estilo"
sprDet.Col = 8
If optPagado Then
    sprDet.Text = "Cierre"
Else
    sprDet.Text = "Avance"
End If
sprDet.Col = 9
sprDet.Text = "Pares"
sprDet.Col = 10
sprDet.Text = "Precio"
sprDet.Col = 11
sprDet.Text = "Pago"


End Sub


Private Sub TitulosResumen()
sprDet.Row = 0
sprDet.Col = 1
sprDet.Text = "cveP"
sprDet.Col = 2
sprDet.Text = "Proceso"
sprDet.Col = 3
sprDet.Text = "cveB"
sprDet.Col = 4
sprDet.Text = "Banda"
sprDet.Col = 5
sprDet.Text = "Pares"

sprDet.Col = 6
sprDet.Text = "Pago"


End Sub

Private Sub optPagado_Click()
txtAño.Enabled = True
txtAño = Year(Date)
txtSemana.Enabled = True
txtSemana = ""
End Sub

Private Sub optPendiente_Click()
txtAño.Enabled = False
txtAño = ""
txtSemana.Enabled = False
txtSemana = ""
End Sub

Private Sub optReporte_Click()
sprDet.MaxRows = 0
End Sub
