VERSION 5.00
Begin {9EB8768B-CDFA-44DF-8F3E-857A8405E1DB} arRepExpODC 
   Caption         =   "ActiveReport2"
   ClientHeight    =   9435
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   20370
   StartUpPosition =   3  'Windows Default
   _ExtentX        =   35930
   _ExtentY        =   16642
   SectionData     =   "arRepExpODC.dsx":0000
End
Attribute VB_Name = "arRepExpODC"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Detail_Format()
    If Val(Format(Field12, "###,###,##0.0000")) = 0 Then Field12 = ""
    If Val(Format(Field18, "###,###,##0.0000")) = 0 Then Field18 = ""
    If Val(Format(Field13, "###,###,##0.0000")) = 0 Then Field13 = ""
    If Val(Format(Field14, "###,###,##0.0000")) = 0 Then Field14 = ""
    If Val(Format(Field17, "###,###,##0.0000")) = 0 Then Field17 = ""

'    If Field17 <> "" Then
''        Field32 = val(Format(Field17, "###,###,##0.0000")) - val(Format(Field14, "###,###,##0.0000"))
'        If val(Format(Field32, "###,###,##0.0000")) < val(Format(Field14, "###,###,##0.0000")) = 0 Then
'
'            Field32.BackColor = 1437632
'        End If
'    Else
'        Field32 = 0
'    End If

    If Val(Format(Field17, "###,###,##0.0000")) <> 0 Then
        If Val(Format(Field17, "###,###,##0.0000")) > Val(Format(Field14, "###,###,##0.0000")) Then
            If Val(Format(Field32, "###,###,##0.0000")) < 0 Then
                Field32.BackColor = 2035432
      
            End If
        Else
'             Field32.BackColor = 1037632
              Field32.BackColor = 16777215
        End If
    Else
        Field32.BackColor = 16777215
    End If
    
    If Val(Format(Field17, "###,###,##0.0000")) = 0 Then Field32 = ""


End Sub
