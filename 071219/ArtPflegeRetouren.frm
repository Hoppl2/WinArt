VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form frmArtPflegeRetouren 
   Caption         =   "Datenpflege - Überleitung in Retouren"
   ClientHeight    =   5715
   ClientLeft      =   1650
   ClientTop       =   1545
   ClientWidth     =   7440
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5715
   ScaleWidth      =   7440
   Begin VB.CommandButton cmdOk 
      Caption         =   "OK"
      Default         =   -1  'True
      Height          =   450
      Left            =   4200
      TabIndex        =   1
      Top             =   4560
      Width           =   1200
   End
   Begin MSFlexGridLib.MSFlexGrid flxRetouren 
      Height          =   2775
      Left            =   480
      TabIndex        =   0
      Top             =   480
      Width           =   4935
      _ExtentX        =   8705
      _ExtentY        =   4895
      _Version        =   393216
      FixedCols       =   0
      BackColor       =   -2147483633
      FocusRect       =   0
      HighLight       =   2
      ScrollBars      =   2
   End
   Begin VB.CommandButton cmdEsc 
      Cancel          =   -1  'True
      Caption         =   "ESC"
      Height          =   450
      Left            =   5880
      TabIndex        =   2
      TabStop         =   0   'False
      Top             =   4560
      Width           =   1200
   End
End
Attribute VB_Name = "frmArtPflegeRetouren"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
        
Private Const DefErrModul = "ARTPFLEGERETOUREN.FRM"

Private Sub cmdEsc_Click()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("cmdEsc_Click")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
Select Case DefErrAnswer(Err.Source, Err.Number, Err.Description, DefErrModul)
Case vbRetry
  Resume
Case vbIgnore
  Resume Next
End Select
End
DefErrEnd:
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!

Unload Me

Call DefErrPop
End Sub

Private Sub cmdOk_Click()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("cmdOk_Click")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
Select Case DefErrAnswer(Err.Source, Err.Number, Err.Description, DefErrModul)
Case vbRetry
  Resume
Case vbIgnore
  Resume Next
End Select
End
DefErrEnd:
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Dim i%, j%

If (ActiveControl.Name = cmdOk.Name) Then
    With flxRetouren
        For i% = .FixedRows To (.Rows - 1)
            .row = i%
            For j% = 4 To 7
                If (Trim(.TextMatrix(i%, j%)) = "") Then
                    .row = i%
                    .col = j%
                    Beep
                    .SetFocus
                    Call clsError.DefErrPop: Exit Sub
                End If
            Next j%
        Next i%
    End With
    Call SpeicherRetouren
    Unload Me
ElseIf (ActiveControl.Name = flxRetouren.Name) Then
    Call EditSatz
End If

Call DefErrPop
End Sub

Private Sub flxRetouren_DblClick()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("flxRetouren_DblClick")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
Select Case DefErrAnswer(Err.Source, Err.Number, Err.Description, DefErrModul)
Case vbRetry
  Resume
Case vbIgnore
  Resume Next
End Select
End
DefErrEnd:
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!

cmdOk.Value = True

Call DefErrPop
End Sub

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("Form_KeyDown")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
Select Case DefErrAnswer(Err.Source, Err.Number, Err.Description, DefErrModul)
Case vbRetry
  Resume
Case vbIgnore
  Resume Next
End Select
End
DefErrEnd:
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Dim ind%

'If (ActiveControl.Name = flxRetouren.Name) And (KeyCode = vbKeyReturn) Then
'    Call EditSatz
'End If

Call DefErrPop
End Sub

Private Sub Form_Load()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("Form_Load")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
Select Case DefErrAnswer(Err.Source, Err.Number, Err.Description, DefErrModul)
Case vbRetry
  Resume
Case vbIgnore
  Resume Next
End Select
End
DefErrEnd:
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Dim i%, spBreite%, ind%, iLief%, iRufzeit%
Dim h$, h2$

Call wpara.InitFont(Me)

With flxRetouren
    .Cols = 12
    .Rows = 2
    .FixedRows = 1
    .FormatString = "<PZN|<Name|>Menge|^Meh|^Lieferant|^Beleg|^BelegDat|>RetM|^Verfall|>AEP||"
    .Rows = 1
        
    Font.Bold = True
    .ColWidth(0) = TextWidth("99999999")
    .ColWidth(1) = TextWidth("Xxxxxx Xxxxxx Xxxxxx Xxxxxx Xxxxx")
    .ColWidth(2) = TextWidth("XXXXXX")
    .ColWidth(3) = TextWidth("XXX")
    .ColWidth(4) = TextWidth("XXXXXXXX (99)")
    .ColWidth(5) = TextWidth("XXXXXXXXXX")
    .ColWidth(6) = TextWidth("99.99.99")
    .ColWidth(7) = TextWidth("9999")
    .ColWidth(8) = TextWidth("999.99")
    .ColWidth(9) = TextWidth("99999.99")
    .ColWidth(10) = 0
    .ColWidth(.Cols - 1) = wpara.FrmScrollHeight '+ 2 * wPara1.FrmBorderHeight
    Font.Bold = False
    
    spBreite% = 0
    For i% = 0 To .Cols - 1
        If (i% < .Cols - 1) And (.ColWidth(i%) > 0) Then
            .ColWidth(i%) = .ColWidth(i%) + TextWidth("X")
        End If
        spBreite% = spBreite% + .ColWidth(i%)
    Next i%
    .Width = spBreite% + 90
    
    Call FlxRetourenBefuellen

    .Top = wpara.TitelY
    .Left = wpara.LinksX
    .Height = 11 * .RowHeight(0) + 90

    .SelectionMode = flexSelectionFree
End With
    

Font.Name = wpara.FontName(0)
Font.Size = wpara.FontSize(0)

Me.Width = flxRetouren.Left + flxRetouren.Width + 2 * wpara.LinksX

With cmdEsc
    .Width = wpara.ButtonX%
    .Height = wpara.ButtonY%
    .Top = flxRetouren.Top + flxRetouren.Height + 150 * wpara.BildFaktor
    .Left = flxRetouren.Left + flxRetouren.Width - .Width
End With
With cmdOk
    .Width = wpara.ButtonX%
    .Height = wpara.ButtonY%
    .Top = cmdEsc.Top
    .Left = cmdEsc.Left - .Width - 150
End With

Me.Height = cmdEsc.Top + cmdEsc.Height + wpara.TitelY% + 90 + wpara.FrmCaptionHeight

Me.Left = frmAction.Left + (frmAction.Width - Me.Width) / 2
Me.Top = frmAction.Top + (frmAction.Height - Me.Height) / 2

Call DefErrPop
End Sub
    
Private Sub flxRetouren_RowColChange()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("flxRetouren_RowColChange")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
Select Case DefErrAnswer(Err.Source, Err.Number, Err.Description, DefErrModul)
Case vbRetry
  Resume
Case vbIgnore
  Resume Next
End Select
End
DefErrEnd:
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!

With flxRetouren
    If (.Visible) Then
        If (.col < 4) Then
            .col = 4
        ElseIf (.col > 9) Then
            .col = 9
        End If
    End If
End With

Call DefErrPop
End Sub

Private Sub FlxRetourenBefuellen()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("FlxRetourenBefuellen")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
Select Case DefErrAnswer(Err.Source, Err.Number, Err.Description, DefErrModul)
Case vbRetry
  Resume
Case vbIgnore
  Resume Next
End Select
End
DefErrEnd:
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Dim i%, j%, k%, abl%, BelegeDa%
Dim h$, h2$, pzn$

With frmAction.flxarbeit(0)
    For i% = 1 To (.Rows - 1)
        If (Trim(.TextMatrix(i%, 0) <> "")) Then
            pzn$ = .TextMatrix(i%, 2)
            
            h$ = ""
            For j% = 2 To 5
                h$ = h$ + .TextMatrix(i%, j%) + vbTab
            Next j%
            
            FabsErrf% = nnek.IndexSearch(0, pzn$, FabsRecno&)
            If (FabsErrf% = 0) Then
                nnek.GetRecord (FabsRecno& + 1)
            
                k% = 0
                
                Call lif.GetRecord(nnek.LiefNr(k%) + 1)
                h2$ = Trim$(lif.kurz)
                If (h2$ <> "") Then
                    If (Asc(Left$(h2$, 1)) >= 32) Then
                        h2$ = h2$ + " (" + Format(nnek.LiefNr(k%), "0") + ")"
                    End If
                End If
                h$ = h$ + h2$ + vbTab + nnek.Beleg(k%) + vbTab + sDate(nnek.BelegDat(k%)) + vbTab + Str$(nnek.lm(k%))
            Else
                h$ = h$ + vbTab + vbTab + vbTab
            End If
            BelegeDa% = (FabsErrf% = 0)
            
            h2$ = ""
            FabsErrf% = ass.IndexSearch(0, pzn$, FabsRecno&)
            If (FabsErrf% = 0) Then
                ass.GetRecord (FabsRecno& + 1)
            
                If (ass.poslag > 0) Then
                    abl% = ass.abl2
                    If (ass.abl1 > abl%) Then abl% = ass.abl1
                    If (abl% > 0) Then
                        h2$ = Right$(sDate(abl%), 4)
                    End If
                End If
            End If
            h$ = h$ + vbTab + h2$
    
            h2$ = ""
            FabsErrf% = ast.IndexSearch(0, pzn$, FabsRecno&)
            If (FabsErrf% = 0) Then
                ast.GetRecord (FabsRecno& + 1)
                h2$ = Format(ast.Aep, "0.00")
            End If
            h$ = h$ + vbTab + h2$
            
            h2$ = ""
            If (BelegeDa%) Then
                h2$ = "*"
            End If
            h$ = h$ + vbTab + h2$
            
            flxRetouren.AddItem h$
        End If
    Next i%
End With

With flxRetouren
    .FillStyle = flexFillRepeat
    .row = .FixedRows
    .col = 4
    .RowSel = .Rows - 1
    .ColSel = 9
    .CellBackColor = vbWhite
    .FillStyle = flexFillSingle
    
    .row = .FixedRows
    .col = 1
    .RowSel = .Rows - 1 ' AnzBestellArtikel%
    .ColSel = 3
    .Sort = 5
    
    .row = .FixedRows
    .col = 4
    .ColSel = .col
End With

Call DefErrPop
End Sub

Sub EditSatz()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("EditSatz")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
Select Case DefErrAnswer(Err.Source, Err.Number, Err.Description, DefErrModul)
Case vbRetry
  Resume
Case vbIgnore
  Resume Next
End Select
End
DefErrEnd:
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Dim i%, k%, ind%, lInd%, rInd%, EditCol%, aRow%, m%, aMeng%, iKalk%, mw%, aufschl%, aCol%, iKalkModus%
Dim PkInd%, BelegeDa%
Dim KalkAvp#, Aep#, avp#, Wert#
Dim KalkText$, Col1$, errtxt$
Dim h$, h2$, pzn$
            
EditCol% = flxRetouren.col

With flxRetouren
'    If (EditCol% <> 8) And (.TextMatrix(.row, 5) = "") Then
'        Call DefErrPop: Exit Sub
'    End If
    pzn$ = .TextMatrix(.row, 0)
    BelegeDa% = (.TextMatrix(.row, 10) <> "")
End With
    
With flxRetouren
    aRow% = .row
    .row = 0
    .CellFontBold = True
    .row = aRow%
End With
            
Load frmEdit
    
If (EditCol% <= 6) And (BelegeDa%) Then
    With frmEdit
        .Left = flxRetouren.Left + flxRetouren.ColPos(4) + 45
        .Left = .Left + Left + wpara.FrmBorderHeight
        .Top = flxRetouren.Top + (flxRetouren.row - flxRetouren.TopRow + 1) * flxRetouren.RowHeight(0)
        .Top = .Top + Top + wpara.FrmBorderHeight + wpara.FrmCaptionHeight
        .Width = flxRetouren.ColPos(8) - flxRetouren.ColPos(4)
        .Height = flxRetouren.RowHeight(0) * 5 + 90
    End With
    With frmEdit.flxEdit
        .Height = frmEdit.ScaleHeight
        frmEdit.Height = .Height
        .Width = frmEdit.ScaleWidth
        .Left = 0
        .Top = 0
        
        .Rows = 0
        .Cols = 4
        
        For i% = 0 To 3
            .ColWidth(i%) = flxRetouren.ColWidth(4 + i%)
            .ColAlignment(i%) = flexAlignLeftCenter
        Next i%
        
        FabsErrf% = nnek.IndexSearch(0, pzn$, FabsRecno&)
        If (FabsErrf% = 0) Then
            nnek.GetRecord (FabsRecno& + 1)
            
            For k% = 0 To 4
                Call lif.GetRecord(nnek.LiefNr(k%) + 1)
                h2$ = Trim$(lif.kurz)
                If (h2$ <> "") Then
                    If (Asc(Left$(h2$, 1)) >= 32) Then
                        h2$ = h2$ + " (" + Format(nnek.LiefNr(k%), "0") + ")"
                    End If
                End If
                h$ = h2$ + vbTab + nnek.Beleg(k%) + vbTab + sDate(nnek.BelegDat(k%)) + vbTab + Str$(nnek.lm(k%))
                .AddItem h$
            Next k%
        End If
        
        .row = 0
        .col = 0
        .ColSel = .Cols - 1
        .Visible = True
    End With
ElseIf (EditCol% = 4) Then
    lInd% = -1
    With frmEdit
        .Left = flxRetouren.Left + flxRetouren.ColPos(EditCol%) + 45
        .Left = .Left + Left + wpara.FrmBorderHeight
        .Top = flxRetouren.Top + flxRetouren.RowHeight(0)
        .Top = .Top + Top + wpara.FrmBorderHeight + wpara.FrmCaptionHeight
        .Width = flxRetouren.ColWidth(EditCol%)
        .Height = flxRetouren.RowHeight(0) * 11 + 90
    End With
    With frmEdit.lstEdit
        .Height = frmEdit.ScaleHeight
        frmEdit.Height = .Height
        .Width = frmEdit.ScaleWidth
        .Left = 0
        .Top = 0
        
        .Clear
        For i% = 1 To AnzLiefNamen
            h$ = LiefNamen$(i% - 1)
            .AddItem h$
        Next i%
        .Visible = True
        EditModus% = 1
    End With
Else
    With frmEdit
        .Left = flxRetouren.Left + flxRetouren.ColPos(EditCol%) + 45
        .Left = .Left + Left + wpara.FrmBorderHeight
        .Top = flxRetouren.Top + (flxRetouren.row - flxRetouren.TopRow + 1) * flxRetouren.RowHeight(0)
        .Top = .Top + Top + wpara.FrmBorderHeight + wpara.FrmCaptionHeight
        .Width = flxRetouren.ColWidth(EditCol%)
        .Height = .txtEdit.Height
    End With
    With frmEdit.txtEdit
        .Width = frmEdit.ScaleWidth
        .Left = 0
        .Top = 0
        h2$ = flxRetouren.TextMatrix(flxRetouren.row, EditCol%)
        .text = h2$
        .BackColor = vbWhite
        .Visible = True
    End With
    
    EditModus% = 0
    If (EditCol% = 5) Then
        EditModus% = 1
    ElseIf (EditCol% = 6) Then
        EditModus% = 10
    ElseIf (EditCol% = 8) Then  'verfall
        EditModus% = 5
    ElseIf (EditCol% = 9) Then
        EditModus% = 4
    End If
End If
    
frmEdit.Show 1
            
With flxRetouren
    aRow% = .row
    .row = 0
    .CellFontBold = False
    .row = aRow%

    If (EditErg%) Then
        If (EditCol% <= 6) And (BelegeDa%) Then
            For i% = 0 To 3
                .TextMatrix(.row, 4 + i%) = ""
                ind% = InStr(EditTxt$, vbTab)
                If (ind% > 0) Then
                    .TextMatrix(.row, 4 + i%) = Trim(Left$(EditTxt$, ind% - 1))
                    EditTxt$ = Mid$(EditTxt$, ind% + 1)
                End If
            Next i%
        Else
            .TextMatrix(.row, EditCol%) = EditTxt$
        End If
        If (EditCol% < 9) Then
            .col = .col + 1
        End If
    End If
End With

Call DefErrPop
End Sub

Sub SpeicherRetouren()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("SpeicherRetouren")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
Select Case DefErrAnswer(Err.Source, Err.Number, Err.Description, DefErrModul)
Case vbRetry
  Resume
Case vbIgnore
  Resume Next
End Select
End
DefErrEnd:
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Dim i%, j%, ind%
Dim h$, Jetzt$, iLifDat$, RetourenZusatz$, pzn$
    
'''''''''''''''''
'If (OpenCreateWawiDB% = 0) Then
'    Call DefErrPop: Exit Sub
'End If
''''''''''''''''

With flxRetouren
    Jetzt$ = Format(Now, "DDMMYY") + Format(Val(Left$(Time$, 2)) * 100 + Val(Mid$(Time$, 4, 2)), "0000")
    For i% = .FixedRows To (.Rows - 1)
        pzn$ = .TextMatrix(i%, 0)
        
        RetourenZusatz$ = ""
        For j% = 0 To 4
            If (j% > 0) Then
                RetourenZusatz$ = RetourenZusatz$ + "@"
            End If
            RetourenZusatz$ = RetourenZusatz$ + .TextMatrix(i%, 5 + j%)
        Next j%
                
        h$ = .TextMatrix(i%, 4)
        ind% = InStr(h$, "(")
        If (ind% > 0) Then
            h$ = Mid$(h$, ind% + 1)
            iLifDat$ = Chr$(Val(Left$(h$, Len(h$) - 1))) + Jetzt$
            Call NeuerRetourenDS(pzn$, iLifDat$, RetourenZusatz$)
        End If
    Next i%
End With
'WawiDB.Close

Call DefErrPop
End Sub

