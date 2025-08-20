VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{65ED66DD-4DAA-499D-95C5-98B8A92C2A2B}#63.0#0"; "nlButton.ocx"
Begin VB.Form frmnlArtPflegePara 
   AutoRedraw      =   -1  'True
   Caption         =   "Datenpflege - Überleitung in Retouren"
   ClientHeight    =   4860
   ClientLeft      =   1650
   ClientTop       =   1545
   ClientWidth     =   8715
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4860
   ScaleWidth      =   8715
   Begin VB.CommandButton cmdF8 
      Caption         =   "&Überschrift (F8)"
      Height          =   450
      Left            =   3960
      TabIndex        =   13
      TabStop         =   0   'False
      Top             =   3480
      Width           =   1200
   End
   Begin VB.CommandButton cmdF3 
      Caption         =   "&Und/Oder (F3)"
      Height          =   450
      Left            =   1320
      TabIndex        =   11
      TabStop         =   0   'False
      Top             =   3840
      Width           =   1200
   End
   Begin VB.CommandButton cmdF5 
      Caption         =   "&Löschen (F5)"
      Height          =   450
      Left            =   2400
      TabIndex        =   12
      TabStop         =   0   'False
      Top             =   3480
      Width           =   1200
   End
   Begin VB.CommandButton cmdF2 
      Caption         =   "&Neu (F2)"
      Height          =   450
      Left            =   240
      TabIndex        =   10
      TabStop         =   0   'False
      Top             =   3360
      Width           =   1200
   End
   Begin VB.PictureBox picControlBox 
      BorderStyle     =   0  'Kein
      Height          =   240
      Index           =   0
      Left            =   5520
      Picture         =   "nlArtPflegePara.frx":0000
      ScaleHeight     =   240
      ScaleWidth      =   240
      TabIndex        =   5
      TabStop         =   0   'False
      Top             =   120
      Visible         =   0   'False
      Width           =   240
   End
   Begin VB.PictureBox picControlBox 
      BorderStyle     =   0  'Kein
      Height          =   240
      Index           =   1
      Left            =   5760
      Picture         =   "nlArtPflegePara.frx":00A9
      ScaleHeight     =   240
      ScaleWidth      =   240
      TabIndex        =   4
      TabStop         =   0   'False
      Top             =   120
      Visible         =   0   'False
      Width           =   240
   End
   Begin VB.PictureBox picControlBox 
      BorderStyle     =   0  'Kein
      Height          =   240
      Index           =   2
      Left            =   6000
      Picture         =   "nlArtPflegePara.frx":015D
      ScaleHeight     =   240
      ScaleWidth      =   240
      TabIndex        =   3
      TabStop         =   0   'False
      Top             =   120
      Visible         =   0   'False
      Width           =   240
   End
   Begin VB.CommandButton cmdOk 
      Caption         =   "OK"
      Default         =   -1  'True
      Height          =   450
      Left            =   6000
      TabIndex        =   1
      Top             =   3480
      Width           =   1200
   End
   Begin MSFlexGridLib.MSFlexGrid flxWinPflegePara 
      Height          =   2175
      Left            =   480
      TabIndex        =   0
      Top             =   480
      Width           =   4815
      _ExtentX        =   8493
      _ExtentY        =   3836
      _Version        =   393216
      FixedCols       =   0
      BackColor       =   -2147483633
      WordWrap        =   -1  'True
      FocusRect       =   0
      HighLight       =   2
      ScrollBars      =   2
   End
   Begin VB.CommandButton cmdEsc 
      Cancel          =   -1  'True
      Caption         =   "ESC"
      Height          =   450
      Left            =   7320
      TabIndex        =   2
      TabStop         =   0   'False
      Top             =   3480
      Width           =   1200
   End
   Begin nlCommandButton.nlCommand nlcmdEsc 
      Height          =   375
      Left            =   7200
      TabIndex        =   6
      Top             =   4080
      Width           =   975
      _ExtentX        =   1720
      _ExtentY        =   661
      Caption         =   "nlCommand"
   End
   Begin nlCommandButton.nlCommand nlcmdOk 
      Height          =   375
      Left            =   6000
      TabIndex        =   7
      Top             =   4080
      Width           =   975
      _ExtentX        =   1720
      _ExtentY        =   661
      Caption         =   "nlCommand"
   End
   Begin nlCommandButton.nlCommand nlcmdF5 
      Height          =   495
      Left            =   2640
      TabIndex        =   8
      TabStop         =   0   'False
      Top             =   4080
      Width           =   615
      _ExtentX        =   1085
      _ExtentY        =   873
      Caption         =   "nlCommand"
   End
   Begin nlCommandButton.nlCommand nlcmdF2 
      Height          =   375
      Left            =   480
      TabIndex        =   9
      TabStop         =   0   'False
      Top             =   3960
      Width           =   735
      _ExtentX        =   1296
      _ExtentY        =   661
      Caption         =   "nlCommand"
   End
   Begin nlCommandButton.nlCommand nlcmdF3 
      Height          =   375
      Left            =   1560
      TabIndex        =   14
      TabStop         =   0   'False
      Top             =   4440
      Width           =   735
      _ExtentX        =   1296
      _ExtentY        =   661
      Caption         =   "nlCommand"
   End
   Begin nlCommandButton.nlCommand nlcmdF8 
      Height          =   495
      Left            =   4200
      TabIndex        =   15
      TabStop         =   0   'False
      Top             =   4080
      Width           =   615
      _ExtentX        =   1085
      _ExtentY        =   873
      Caption         =   "nlCommand"
   End
End
Attribute VB_Name = "frmnlArtPflegePara"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim HochfahrenAktiv%

Dim EditAktiv%
Dim EditSpaltenAktiv%(50)
       
Private Const DefErrModul = "NLARTPFLEGEPARA.FRM"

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
Dim sOrgArtPflegeParaEdit$, h$

If (ActiveControl.Name = cmdOk.Name) Or (ActiveControl.Name = nlcmdOk.Name) Then
    If (EditAktiv%) Then
        If (SpeicherAnalyseDefinition = 0) Then
            Call DefErrPop: Exit Sub
        End If
    End If
    ParaModus = 2
    
'    With flxRetouren
'        For i% = .FixedRows To (.Rows - 1)
'            .row = i%
'            For j% = 4 To 7
'                If (Trim(.TextMatrix(i%, j%)) = "") Then
'                    .row = i%
'                    .col = j%
'                    Beep
'                    .SetFocus
'                    Call clsError.DefErrPop: Exit Sub
'                End If
'            Next j%
'        Next i%
'    End With
'    Call SpeicherRetouren
    Unload Me
ElseIf (ActiveControl.Name = flxWinPflegePara.Name) Then
    Dim sBool$, sVergleich$, sAuswahlPara$, sHeader$
    
    With flxWinPflegePara
        h = .TextMatrix(.row, 0)
        If (h = "UND") Then
            h = CStr(UND) + ";UND°"
        ElseIf (h = "ODER") Then
            h = CStr(ODER) + ";ODER°"
        ElseIf (h = "   ") Then
            h = CStr(STD) + ";   °"
        ElseIf (h = "SUM") Then
            h = CStr(SUM) + ";SUM°"
        ElseIf (h = "AVG") Then
            h = CStr(AVG) + ";AVG°"
        End If
        sArtPflegeParaEdit = CStr(.row) + h + .TextMatrix(.row, 2)
    End With
    sOrgArtPflegeParaEdit = sArtPflegeParaEdit
    frmnlArtPflegeParaEdit.Show 1
    
    If (sArtPflegeParaEdit = "") And (flxWinPflegePara.Rows <= 1) Then
        Unload Me
        Call DefErrPop: Exit Sub
    End If
    
    If (sArtPflegeParaEdit <> "") And (sOrgArtPflegeParaEdit <> sArtPflegeParaEdit) Then
        sBool = ""
        sVergleich = ""
        sHeader = ""
        For i = 0 To (AnzAnalysePara(ParaModus) - 1)
            If (AnalyseParaId(ParaModus, i) = UND) Or (AnalyseParaId(ParaModus, i) = ODER) Then
                sBool = AnalyseParaName(ParaModus, i)
                sVergleich = ""
                sAuswahlPara = ""
                sHeader = ""
            ElseIf (AnalyseParaId(ParaModus, i) = STD) Or (AnalyseParaId(ParaModus, i) = SUM) Or (AnalyseParaId(ParaModus, i) = AVG) Then
                sBool = AnalyseParaName(ParaModus, i)
                sVergleich = ""
                sAuswahlPara = ""
                sHeader = ""
            Else
                h = AnzeigeParaName(AnalyseParaName(ParaModus, i))
                If (AnalyseParaKey(ParaModus, i) <> "") Then
                    h = AnzeigeParaName(AnalyseParaKey(ParaModus, i)) + "/" + h
                End If
                sVergleich = sVergleich + " " + h
            
                sAuswahlPara = sAuswahlPara + Str(AnalyseParaId(ParaModus, i)) + ";" + AnalyseParaName(ParaModus, i)
                If (AnalyseParaKey(ParaModus, i) <> "") Then
                    sAuswahlPara = sAuswahlPara + ";" + AnalyseParaKey(ParaModus, i)
                End If
                sAuswahlPara = sAuswahlPara + "°"
            
                h = AnzeigeParaName(AnalyseParaName(ParaModus, i), 1)
                If (AnalyseParaKey(ParaModus, i) <> "") Then
                    h = AnzeigeParaName(AnalyseParaKey(ParaModus, i), 1) + "/" + h
                End If
                sHeader = sHeader + " " + h
            End If
        Next i
        With flxWinPflegePara
            .TextMatrix(.row, 0) = sBool
            .TextMatrix(.row, 1) = sVergleich
            .TextMatrix(.row, 2) = sAuswahlPara
            .TextMatrix(.row, 3) = sHeader
            If (.row = (.Rows - 1)) Then
                .AddItem ""
                .RowHeight(.Rows - 1) = .RowHeight(0)
            End If
            .row = .row + 1
        End With
        
        EditAktiv = True
    End If
End If

Call DefErrPop
End Sub

Private Sub cmdF2_Click()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("cmdF2_Click")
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
Dim i%
Dim sBool$, sVergleich$, sAuswahlPara$, sHeader$, h$

With flxWinPflegePara
    sArtPflegeParaEdit = CStr(.row) + ""
End With
frmnlArtPflegeParaEdit.Show 1

'If (sArtPflegeParaEdit = "") And (flxWinPflegePara.Rows <= 1) Then
'    Unload Me
'    Call DefErrPop: Exit Sub
'End If
    
If (sArtPflegeParaEdit <> "") Then
    sBool = ""
    sVergleich = ""
    sHeader = ""
    For i = 0 To (AnzAnalysePara(ParaModus) - 1)
        If (AnalyseParaId(ParaModus, i) = UND) Or (AnalyseParaId(ParaModus, i) = ODER) Then
            sBool = AnalyseParaName(ParaModus, i)
            sVergleich = ""
            sAuswahlPara = ""
            sHeader = ""
        ElseIf (AnalyseParaId(ParaModus, i) = STD) Or (AnalyseParaId(ParaModus, i) = SUM) Or (AnalyseParaId(ParaModus, i) = AVG) Then
            sBool = AnalyseParaName(ParaModus, i)
            sVergleich = ""
            sAuswahlPara = ""
            sHeader = ""
        Else
            h = AnzeigeParaName(AnalyseParaName(ParaModus, i))
            If (AnalyseParaKey(ParaModus, i) <> "") Then
                h = AnzeigeParaName(AnalyseParaKey(ParaModus, i)) + "/" + h
            End If
            sVergleich = sVergleich + " " + h
        
            sAuswahlPara = sAuswahlPara + Str(AnalyseParaId(ParaModus, i)) + ";" + AnalyseParaName(ParaModus, i)
            If (AnalyseParaKey(ParaModus, i) <> "") Then
                sAuswahlPara = sAuswahlPara + ";" + AnalyseParaKey(ParaModus, i)
            End If
            sAuswahlPara = sAuswahlPara + "°"
        
            
            h = AnzeigeParaName(AnalyseParaName(ParaModus, i), 1)
            If (AnalyseParaKey(ParaModus, i) <> "") Then
                h = AnzeigeParaName(AnalyseParaKey(ParaModus, i), 1) + "/" + h
            End If
            sHeader = sHeader + " " + h
        End If
    Next i
    With flxWinPflegePara
        .AddItem "", .row
        .RowHeight(.row) = .RowHeight(0)
        .TextMatrix(.row, 0) = sBool
        .TextMatrix(.row, 1) = sVergleich
        .TextMatrix(.row, 2) = sAuswahlPara
        .TextMatrix(.row, 3) = sHeader
        If (ParaModus = 0) And (.TextMatrix(.row + 1, 0) = "") Then
            .TextMatrix(.row + 1, 0) = "UND"
        End If
    End With
    
    EditAktiv = True
End If

Call DefErrPop
End Sub

Private Sub cmdF3_Click()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("cmdF3_Click")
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
Dim h$

With flxWinPflegePara
    If (ParaModus = 1) Or (.row > 1) Then
        If (.TextMatrix(.row, 1) = "") Then
        ElseIf (ParaModus = 0) Then
            If (.TextMatrix(.row, 0) = "UND") Then
                .TextMatrix(.row, 0) = "ODER"
            Else
                .TextMatrix(.row, 0) = "UND"
            End If
            EditAktiv = True
        ElseIf (ParaModus = 1) Then
            If (Trim(.TextMatrix(.row, 0)) = "") Then
                .TextMatrix(.row, 0) = "SUM"
            ElseIf (.TextMatrix(.row, 0) = "SUM") Then
                .TextMatrix(.row, 0) = "AVG"
            Else
                .TextMatrix(.row, 0) = "   "
            End If
            EditAktiv = True
        End If
    End If
End With

Call DefErrPop
End Sub

Private Sub cmdF5_Click()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("cmdF5_Click")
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

With flxWinPflegePara
    If (.Rows > 2) Then
        .RemoveItem .row
        If (.row = (.Rows - 1)) Then
            .AddItem ""
            .RowHeight(.Rows - 1) = .RowHeight(0)
        End If
        .TextMatrix(.row, 0) = ""
    ElseIf (.Rows = 2) Then
        .TextMatrix(1, 0) = ""
        .TextMatrix(1, 1) = ""
        .TextMatrix(1, 2) = ""
    End If
    EditAktiv = True
End With

Call DefErrPop
End Sub

Private Sub cmdF8_Click()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("cmdF8_Click")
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
Dim s$

With flxWinPflegePara
    If (.TextMatrix(.row, 3) <> "") Then
        s = .TextMatrix(.row, 3)
        s$ = Trim(MyInputBox("Überschrift der aktuellen Spalte:", "Spalten-Überschrift", s$))
        If (s <> "") Then
            .TextMatrix(.row, 3) = s
            EditSpaltenAktiv(.row) = True
            EditAktiv = True
        End If
    End If
End With

Call DefErrPop
End Sub

Private Sub flxWinPflegePara_DblClick()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("flxWinPflegePara_DblClick")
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
Dim c As Control

If (para.Newline) Then
    If (Shift And vbAltMask) And (KeyCode <> 18) Then
        On Error Resume Next
        For Each c In Controls
            If (TypeOf c Is nlCommand) Then
                If (c.Accelerator <> "") And (c.Enabled) Then
                    If (Asc(c.Accelerator) = KeyCode) Then
                        c.SetFocus
                        c.Value = 1
'                        Exit For
                        Call DefErrPop: Exit Sub
                    End If
                End If
            End If
        Next
        On Error GoTo DefErr
    End If
End If

If (para.Newline) Then
    If (KeyCode = vbKeyF2) Then
        nlcmdF2.Value = True
    ElseIf (KeyCode = vbKeyF3) Then
        nlcmdF3.Value = True
    ElseIf (KeyCode = vbKeyF5) Then
        nlcmdF5.Value = True
    ElseIf (KeyCode = vbKeyF8) Then
        nlcmdF8.Value = True
    End If
Else
    If (KeyCode = vbKeyF2) Then
        cmdF2.Value = True
    ElseIf (KeyCode = vbKeyF3) Then
        cmdF3.Value = True
    ElseIf (KeyCode = vbKeyF5) Then
        cmdF5.Value = True
    ElseIf (KeyCode = vbKeyF8) Then
        cmdF8.Value = True
    End If
End If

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
Dim iAdd%, iAdd2%
Dim h$, h2$
Dim c As Control

HochfahrenAktiv% = True

With frmAction
    Me.Caption = Mid(.lblAuswahl(ParaModus).Caption, 2) + "  " + Left(.cboAuswahl(ParaModus).text, 30)
End With

Call wpara.InitFont(Me)

With flxWinPflegePara
    .Cols = 5
    .Rows = 11
    .FixedRows = 1
    If (ParaModus = 0) Then
        .FormatString = "^und/oder|<Bedingung|<Para||"
    Else
        .FormatString = "^Sum/Avg|<Ausdruck|<Para|<Überschrift|"
    End If
    .Rows = 1
        
    Font.Bold = True
    .ColWidth(0) = TextWidth("und/oder")
    .ColWidth(1) = TextWidth(String(70, "X"))
    .ColWidth(2) = 0
    If (ParaModus = 0) Then
        .ColWidth(3) = 0
    Else
        .ColWidth(3) = TextWidth(String(30, "X"))
    End If
    .ColWidth(.Cols - 1) = wpara.FrmScrollHeight '+ 2 * wPara1.FrmBorderHeight
    Font.Bold = False
    
    spBreite% = 0
    For i% = 0 To .Cols - 1
        If (i% < .Cols - 1) And (.ColWidth(i%) > 0) Then
            .ColWidth(i%) = .ColWidth(i%) + TextWidth("X")
        End If
        spBreite% = spBreite% + .ColWidth(i%)
    Next i%
    .Width = spBreite%
    If (para.Newline = 0) Then
        .Width = .Width + 90
    End If
    
    .RowHeight(0) = .RowHeight(0) * 2
    Call FlxWinParaBefuellen

    .Top = wpara.TitelY
    .Left = wpara.LinksX
    .Height = 15 * .RowHeight(0)
    If (para.Newline = 0) Then
        .Height = .Height + 90
    End If

    .SelectionMode = flexSelectionByRow
End With
    

Font.Name = wpara.FontName(0)
Font.Size = wpara.FontSize(0)

Me.Width = flxWinPflegePara.Left + flxWinPflegePara.Width + 2 * wpara.LinksX

With cmdEsc
    .Width = wpara.ButtonX%
    .Height = wpara.ButtonY%
    .Top = flxWinPflegePara.Top + flxWinPflegePara.Height + 150 * wpara.BildFaktor
    .Left = flxWinPflegePara.Left + flxWinPflegePara.Width - .Width
End With
With cmdOk
    .Width = wpara.ButtonX%
    .Height = wpara.ButtonY%
    .Top = cmdEsc.Top
    .Left = cmdEsc.Left - .Width - 150
End With

With cmdF2
    .Width = TextWidth(.Caption) + 150
    .Height = wpara.ButtonY
    .Top = cmdEsc.Top
    .Left = flxWinPflegePara.Left
    .Visible = True
End With
With cmdF3
    .Width = TextWidth(.Caption) + 150
    .Height = wpara.ButtonY
    .Top = cmdEsc.Top
    .Left = cmdF2.Left + cmdF2.Width + 150
    If (ParaModus = 1) Then
        .Caption = "&Sum/Avg (F3)"
    End If
End With
With cmdF5
    .Width = TextWidth(.Caption) + 150
    .Height = wpara.ButtonY
    .Top = cmdEsc.Top
    .Left = cmdF3.Left + cmdF3.Width + 150
End With
With cmdF8
    .Width = TextWidth(.Caption) + 150
    .Height = wpara.ButtonY
    .Top = cmdEsc.Top
    .Left = cmdF5.Left + cmdF5.Width + 150
End With

Me.Height = cmdEsc.Top + cmdEsc.Height + wpara.TitelY% + 90 + wpara.FrmCaptionHeight

If (para.Newline) Then
    iAdd = wpara.NlFlexBackY
    iAdd2 = wpara.NlCaptionY
    
    With flxWinPflegePara
'        .ScrollBars = flexScrollBarNone
        .BorderStyle = 0
'        .Width = .Width - 90
'        .Height = .Height - 90
        .GridLines = flexGridFlat
        .GridLinesFixed = flexGridFlat
        .GridColorFixed = .GridColor
        .BackColor = wpara.nlFlexBackColor    'vbWhite
        .BackColorBkg = wpara.nlFlexBackColor    'vbWhite
        .BackColorFixed = wpara.nlFlexBackColorFixed   ' RGB(199, 176, 123)
        .BackColorSel = wpara.nlFlexBackColorSel  ' RGB(232, 217, 172)
        .ForeColorSel = vbBlack
        
        .Left = .Left + iAdd
        .Left = 2 * iAdd
        .Top = .Top + iAdd
    End With
    
    cmdOk.Top = cmdOk.Top + 2 * iAdd
    cmdEsc.Top = cmdEsc.Top + 2 * iAdd
    
    Width = Width + 2 * iAdd
    Height = Height + 2 * iAdd

    On Error Resume Next
    For Each c In Controls
        If (c.Container Is Me) Then
            c.Top = c.Top + iAdd2
        End If
    Next
    On Error GoTo DefErr
    
    Height = Height + iAdd2
    Width = Width + iAdd2 '+ 600
    
    With nlcmdOk
        .Init
'        .Left = (Me.ScaleWidth - (.Width * 2 + 300)) / 2
        .Top = flxWinPflegePara.Top + flxWinPflegePara.Height + 600 * wpara.FaktorY
        .Top = .Top + iAdd
        .Caption = cmdOk.Caption
        .TabIndex = cmdOk.TabIndex
        .Enabled = cmdOk.Enabled
        .Default = cmdOk.Default
        .Cancel = cmdOk.Cancel
        .Visible = True
    End With
    cmdOk.Visible = False

    With nlcmdEsc
        .Init
'        .Left = nlcmdOk.Left + .Width + 300
        .Top = nlcmdOk.Top
        .Caption = cmdEsc.Caption
        .TabIndex = cmdEsc.TabIndex
        .Enabled = cmdEsc.Enabled
        .Default = cmdEsc.Default
        .Cancel = cmdEsc.Cancel
        .Visible = True
    End With
    cmdEsc.Visible = False

    With nlcmdF2
        .Init
        .Left = flxWinPflegePara.Left
        .Top = nlcmdOk.Top
        .Caption = cmdF2.Caption
        .TabIndex = cmdF2.TabIndex
        .Enabled = cmdF2.Enabled
        .Visible = True
        .AutoSize = True
    End With
    cmdF2.Visible = False

    With nlcmdF3
        .Init
        .Left = nlcmdF2.Left + nlcmdF2.Width + 150
        .Top = nlcmdOk.Top
        .Caption = cmdF3.Caption
        .TabIndex = cmdF3.TabIndex
        .Enabled = cmdF3.Enabled
        .Visible = True
        .AutoSize = True
    End With
    cmdF3.Visible = False

    With nlcmdF5
        .Init
        .Left = nlcmdF3.Left + nlcmdF3.Width + 150
        .Top = nlcmdOk.Top
        .Caption = cmdF5.Caption
        .TabIndex = cmdF5.TabIndex
        .Enabled = cmdF5.Enabled
        .Visible = True
        .AutoSize = True
    End With
    cmdF5.Visible = False

    With nlcmdF8
        .Init
        .Left = nlcmdF5.Left + nlcmdF5.Width + 150
        .Top = nlcmdOk.Top
        .Caption = cmdF8.Caption
        .TabIndex = cmdF8.TabIndex
        .Enabled = cmdF8.Enabled
        .Visible = (ParaModus = 1)
        .AutoSize = True
    End With
    cmdF8.Visible = False

    Me.Width = flxWinPflegePara.Left + flxWinPflegePara.Width + 600 * wpara.FaktorX
    Me.Height = nlcmdOk.Top + nlcmdOk.Height + wpara.FrmCaptionHeight + iAdd2

'    nlcmdOk.Left = (Me.Width - (nlcmdOk.Width * 2 + 300)) / 2
'    nlcmdEsc.Left = nlcmdOk.Left + nlcmdEsc.Width + 300
    nlcmdEsc.Left = flxWinPflegePara.Left + flxWinPflegePara.Width - nlcmdEsc.Width
    nlcmdOk.Left = nlcmdEsc.Left - nlcmdOk.Width - 150

    Call wpara.NewLineWindow(Me, nlcmdEsc.Top)
    With flxWinPflegePara
        RoundRect hdc, (.Left - iAdd) / Screen.TwipsPerPixelX, (.Top - iAdd) / Screen.TwipsPerPixelY, (.Left + .Width + iAdd) / Screen.TwipsPerPixelX, (.Top + .Height + iAdd) / Screen.TwipsPerPixelY, 20, 20
    End With
    
    On Error Resume Next
    For Each c In Controls
'        If (c.Container Is Me) Then
            If (c.Tag <> "0") Then
                If (TypeOf c Is Label) Then
                    c.BackStyle = 0 'duchsichtig
                ElseIf (TypeOf c Is TextBox) Or (TypeOf c Is ComboBox) Then
                    If (TypeOf c Is ComboBox) Then
                        Call wpara.ControlBorderless(c)
                    ElseIf (c.Appearance = 1) Then
                        Call wpara.ControlBorderless(c, 2, 2)
                    Else
                        Call wpara.ControlBorderless(c, 1, 1)
                    End If
    
                    If (c.Enabled) Then
                        c.BackColor = vbWhite
                    Else
                        c.BackColor = Me.BackColor
                    End If
    
    '                If (c.Visible) Then
                        With c.Container
                            .ForeColor = RGB(180, 180, 180) ' vbWhite
                            .FillStyle = vbSolid
                            .FillColor = c.BackColor
    
                            RoundRect .hdc, (c.Left - 60) / Screen.TwipsPerPixelX, (c.Top - 30) / Screen.TwipsPerPixelY, (c.Left + c.Width + 60) / Screen.TwipsPerPixelX, (c.Top + c.Height + 15) / Screen.TwipsPerPixelY, 10, 10
                        End With
    '                End If
                End If
'            End If
        End If
    Next
    On Error GoTo DefErr
    
Else
    nlcmdOk.Visible = False
    nlcmdEsc.Visible = False
End If

Me.Left = frmAction.Left + (frmAction.Width - Me.Width) / 2
Me.Top = frmAction.Top + (frmAction.Height - Me.Height) / 2

EditAktiv = 0

Call DefErrPop
End Sub
    
Private Sub flxWinPflegePara_RowColChange()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("flxWinPflegePara_RowColChange")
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

With flxWinPflegePara
    .col = 0
    .ColSel = .Cols - 1
'    If (.Visible) Then
'        If (.col < 4) Then
'            .col = 4
'        ElseIf (.col > 9) Then
'            .col = 9
'        End If
'    End If
End With

Call DefErrPop
End Sub

Private Sub FlxWinParaBefuellen()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("FlxWinParaBefuellen")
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
Dim i%, j%, k%, abl%, BelegeDa%, iLiefNr%, iMenge%, ind%
Dim h$, h2$, pzn$, sBool$, sVergleich$, sAuswahlPara$, sHeader$

With frmAction.cboAuswahl(ParaModus)
    ind% = .ListIndex
    h$ = .text
End With
If (ind = 0) Then
    AktAnalyseName$(ParaModus) = ""
    AktAnalyseNr%(ParaModus) = 0
Else
    AktAnalyseName$(ParaModus) = Trim(Left$(h$, 100))
    AktAnalyseNr%(ParaModus) = Val(Right$(h$, 5))
End If

Call HoleAnalyseDefinition(ParaModus)
    
With flxWinPflegePara
    If (AnzAnalysePara(ParaModus) > 0) Then
        sBool = ""
        sVergleich = ""
        sAuswahlPara = ""   'CStr(ODER) + ";ODER°"
        sHeader = ""
        For i = 0 To (AnzAnalysePara(ParaModus) - 1)
            If (AnalyseParaId(ParaModus, i) = UND) Or (AnalyseParaId(ParaModus, i) = ODER) Then
                .AddItem sBool + vbTab + sVergleich + vbTab + sAuswahlPara + vbTab + sHeader
                sBool = AnalyseParaName(ParaModus, i)
                sVergleich = ""
                sAuswahlPara = ""
                sHeader = ""
            ElseIf (AnalyseParaId(ParaModus, i) = STD) Or (AnalyseParaId(ParaModus, i) = SUM) Or (AnalyseParaId(ParaModus, i) = AVG) Then
                If (sVergleich <> "") Then
                    .AddItem sBool + vbTab + sVergleich + vbTab + sAuswahlPara + vbTab + sHeader
                End If
                sBool = AnalyseParaName(ParaModus, i)
                sVergleich = ""
                sAuswahlPara = ""
                sHeader = ""
            Else
                h = AnzeigeParaName(AnalyseParaName(ParaModus, i))
                If (AnalyseParaKey(ParaModus, i) <> "") Then
                    h = AnzeigeParaName(AnalyseParaKey(ParaModus, i)) + "/" + h
                End If
                sVergleich = sVergleich + " " + h
            
                sAuswahlPara = sAuswahlPara + Str(AnalyseParaId(ParaModus, i)) + ";" + AnalyseParaName(ParaModus, i)
                If (AnalyseParaKey(ParaModus, i) <> "") Then
                    sAuswahlPara = sAuswahlPara + ";" + AnalyseParaKey(ParaModus, i)
                End If
                sAuswahlPara = sAuswahlPara + "°"
            
                If (AusgabeParaHeader(.Rows - 1) = "") Then
                    h = AnzeigeParaName(AnalyseParaName(ParaModus, i), 1)
                    If (AnalyseParaKey(ParaModus, i) <> "") Then
                        h = AnzeigeParaName(AnalyseParaKey(ParaModus, i), 1) + "/" + h
                    End If
                    sHeader = sHeader + " " + h
                Else
                    sHeader = AusgabeParaHeader(.Rows - 1)
                End If
            End If
        Next i
        .AddItem sBool + vbTab + sVergleich + vbTab + sAuswahlPara + vbTab + sHeader
    End If
    .AddItem ""
    
    For i = 1 To (.Rows - 1)
        .RowHeight(i) = .RowHeight(0)
    Next i
    '    .FillStyle = flexFillRepeat
    '    .row = .FixedRows
    '    .col = 4
    '    .RowSel = .Rows - 1
    '    .ColSel = 9
    '    .CellBackColor = vbWhite
    '    .FillStyle = flexFillSingle
    '
    '    .row = .FixedRows
    '    .col = 1
    '    .RowSel = .Rows - 1 ' AnzBestellArtikel%
    '    .ColSel = 3
    '    .Sort = 5
    
    .row = .FixedRows
    .col = 0
    .ColSel = .Cols - 1
End With

Call DefErrPop
End Sub

Private Sub Form_MouseDown(Button As Integer, Shift As Integer, X As Single, y As Single)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("Form_MouseDown")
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
    
If (y <= wpara.NlCaptionY) Then
    ReleaseCapture
    SendMessage hWnd, WM_NCLBUTTONDOWN, HTCAPTION, 0&
End If

Call DefErrPop
End Sub

Private Sub Form_MouseMove(Button As Integer, Shift As Integer, X As Single, y As Single)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("Form_MouseMove")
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
Dim c As Object

On Error Resume Next
For Each c In Controls
    If (TypeOf c Is nlCommand) Then
        If (c.MouseOver) Then
            c.MouseOver = 0
        End If
    End If
Next
On Error GoTo DefErr

Call DefErrPop
End Sub

Private Sub Form_Resize()
If (para.Newline) And (Me.Visible) Then
    CurrentX = wpara.NlFlexBackY
    CurrentY = (wpara.NlCaptionY - TextHeight(Caption)) / 2
    ForeColor = vbBlack
    Me.Print Caption
End If
If (HochfahrenAktiv%) And (Me.Visible) Then
    If (flxWinPflegePara.TextMatrix(1, 1) = "") Then
        nlcmdOk.Value = 1
    End If
    
    HochfahrenAktiv = 0
End If
End Sub

Private Sub nlcmdOk_Click()
Call cmdOk_Click
End Sub

Private Sub nlcmdEsc_Click()
Call cmdEsc_Click
End Sub

Private Sub nlcmdF2_Click()
Call cmdF2_Click
End Sub

Private Sub nlcmdF3_Click()
Call cmdF3_Click
End Sub

Private Sub nlcmdF5_Click()
Call cmdF5_Click
End Sub

Private Sub nlcmdF8_Click()
Call cmdF8_Click
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)

If (para.Newline) Then
    If (KeyAscii = 13) Then
        Call nlcmdOk_Click
    ElseIf (KeyAscii = 27) Then
        Call nlcmdEsc_Click
    End If
End If

End Sub

Private Sub picControlBox_Click(index As Integer)

If (index = 0) Then
    Me.WindowState = vbMinimized
ElseIf (index = 1) Then
    Me.WindowState = vbNormal
Else
    Unload Me
End If

End Sub

'Sub HoleListenDefinition(ListenNr%)
''DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
'Call DefErrFnc("HoleListenDefinition")
'Call DefErrMod(DefErrModul)
'On Error GoTo DefErr
'GoTo DefErrEnd
'DefErr:
'Select Case DefErrAnswer(Err.Source, Err.Number, Err.Description, DefErrModul)
'Case vbRetry
'  Resume
'Case vbIgnore
'  Resume Next
'End Select
'End
'DefErrEnd:
''DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
'Dim i%, j%, ind%, iVal%, iListenNr%
'Dim l&
'Dim h$, h2$, sKey$, sSection$, IniName$
'
'iListenNr% = ListenNr%
'If (ListenNr% <= 100) Then
'    IniName$ = WINPFLEG_OP
'Else
'    IniName$ = WINPFLEG_APO
'    iListenNr% = iListenNr% - 300
'End If
'
'sSection$ = Format(iListenNr%, "000")
'
'h$ = Space$(100)
'l& = GetPrivateProfileString(sSection$, "Name", h$, h$, 101, IniName$)
'h$ = Trim$(Left$(h$, l&))
'AktListenName$ = h$
'
'AnzAuswahlPara = 0
''For i% = 1 To 7
'For i% = 1 To 50
'    h$ = Space$(100)
'    sKey$ = "Feld" + Format(i%, "00")
'    l& = GetPrivateProfileString(sSection$, sKey$, h$, h$, 101, IniName$)
'    If (Trim(h$) = "") Then
'        Exit For
'    End If
'
'    ind% = InStr(h$, ";")
'    If (ind% = 0) Then
'        Exit For
'    End If
'
'    AuswahlParaId(i - 1) = Val(Left(h, ind - 1))
'    AuswahlParaKey(i - 1) = ""
'    h = Trim(Mid(h, ind + 1))
'    If (Right(h, 1) = Chr(0)) Then
'        h = Left(h, Len(h) - 1)
'    End If
'    ind% = InStr(h$, ";")
'    If (ind% = 0) Then
'        AuswahlParaName(i - 1) = h
'    Else
'        AuswahlParaName(i - 1) = Trim(Left(h, ind - 1))
'        AuswahlParaKey(i - 1) = Trim(Mid(h, ind + 1))
'    End If
'
'    AnzAuswahlPara = i
'Next i%
'
'Call DefErrPop
'End Sub

Function SpeicherAnalyseDefinition%()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("SpeicherAnalyseDefinition%")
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
Dim i%, j%, k%, wi%, MaxWi%, ind%, ind2%, sperren%, spBreite%(3), AnzR%, ret%
Dim iListenNr%, TuEs%
Dim lNr&, l&
Dim h$, h2$, sSection$, sKey$

SpeicherAnalyseDefinition = 0
Do
    h$ = Trim(MyInputBox("Name der LISTE:", Me.Caption, AktAnalyseName$(ParaModus)))
    If (h$ = "") Then
        Call DefErrPop: Exit Function
    End If

    If (UCase(h$) <> UCase(AktAnalyseName$(ParaModus))) Then
        With frmAction.cboAuswahl(ParaModus)
            For i% = 1 To .ListCount
                h2$ = UCase(.List(i% - 1))
                h2$ = Trim(Left$(h2$, Len(h2$) - 5))
                If (h2$ = UCase(h$)) Then
                    iListenNr% = Val(Right$(.List(i% - 1), 5))
                    If (iListenNr% <= 100) Then
                        Call MessageBox("Problem: Liste '" + h$ + "' darf NICHT verändert werden!", vbInformation)
                        Call DefErrPop: Exit Function
                    Else
                        ret% = MessageBox("Liste '" + h$ + "' bereits vorhanden!" + vbCr + "Überschreiben ?", vbYesNo Or vbDefaultButton2 Or vbQuestion)
                        If (ret% = vbYes) Then
                            AktAnalyseNr%(ParaModus) = iListenNr%
                            AktAnalyseName$(ParaModus) = h$
                            Exit For
                        Else
                            Call DefErrPop: Exit Function
                        End If
                    End If
                End If
            Next i%
        End With
    End If

    If (AktAnalyseNr%(ParaModus) > 0) And (AktAnalyseNr%(ParaModus) <= 100) And (UCase(h$) = UCase(AktAnalyseName$(ParaModus))) Then
        Call MessageBox("Problem: Liste '" + h$ + "' darf NICHT verändert werden!", vbInformation)
        Call DefErrPop: Exit Function
    Else
        Exit Do
    End If
Loop
If (AktAnalyseNr%(ParaModus) = 0) Or (UCase(h$) <> UCase(AktAnalyseName$(ParaModus))) Then
    MaxAnalyseNr%(ParaModus) = MaxAnalyseNr%(ParaModus) + 1
    AktAnalyseNr%(ParaModus) = MaxAnalyseNr%(ParaModus)
End If

sSection = Format(AktAnalyseNr%(ParaModus) - 300, "000")
If (ParaModus = 1) Then
    sSection = "A" + sSection
End If

l& = WritePrivateProfileString(sSection$, "Typ", CStr(ProgrammTyp), WINPFLEG_APO)

AktAnalyseName$(ParaModus) = h$
l& = WritePrivateProfileString(sSection$, "Name", AktAnalyseName$(ParaModus), WINPFLEG_APO)

With flxWinPflegePara
    k = 1
    For i = 1 To (.Rows - 1)
        If (.TextMatrix(i, 1) = "") Then
            Exit For
        End If
        
        h = .TextMatrix(i, 0)
        If (h = "UND") Then
            h = CStr(UND) + ";UND"
        ElseIf (h = "ODER") Then
            h = CStr(ODER) + ";ODER"
        ElseIf (h = "SUM") Then
            h = CStr(SUM) + ";SUM"
        ElseIf (h = "AVG") Then
            h = CStr(AVG) + ";AVG"
        ElseIf (ParaModus = 1) Then 'If (h = "STD") Then
            h = CStr(STD) + ";"
        End If
        If (h <> "") Then
            sKey$ = "Feld" + Format(k%, "00")
            l& = WritePrivateProfileString(sSection$, sKey$, h$, WINPFLEG_APO)
            k = k + 1
        End If
        
        h = .TextMatrix(i, 2)
        For j% = 1 To 100
            ind = InStr(h, "°")
            If (ind > 0) Then
                h2 = Left(h, ind - 1)
            
                ind2% = InStr(h2$, ";")
                If (ind2% = 0) Then
                    Exit For
                End If
                
                AnalyseParaId(ParaModus, 0) = Val(Left(h2, ind2 - 1))
                AnalyseParaKey(ParaModus, 0) = ""
                h2 = Trim(Mid(h2, ind2 + 1))
                If (Right(h2, 1) = Chr(0)) Then
                    h2 = Left(h2, Len(h2) - 1)
                End If
                ind2% = InStr(h2$, ";")
                If (ind2% = 0) Then
                    AnalyseParaName(ParaModus, 0) = h2
                Else
                    AnalyseParaName(ParaModus, 0) = Trim(Left(h2, ind2 - 1))
                    AnalyseParaKey(ParaModus, 0) = Trim(Mid(h2, ind2 + 1))
                End If
                
                h2$ = CStr(AnalyseParaId(ParaModus, 0)) + ";" + AnalyseParaName(ParaModus, 0)
                If (AnalyseParaKey(ParaModus, 0) <> "") Then
                    h2 = h2 + ";" + AnalyseParaKey(ParaModus, 0)
                End If
                        
                sKey$ = "Feld" + Format(k%, "00")
                l& = WritePrivateProfileString(sSection$, sKey$, h2$, WINPFLEG_APO)
                k = k + 1
            
                h = Mid(h, ind + 1)
            Else
                If (EditSpaltenAktiv(i)) Then
                    h2 = ""
                    If (j <= 3) Then
                        ind2 = FeldIndex(0)
                        If (ind2 >= 0) Then
                            sKey$ = "Feld" + Format(ind2%, "000")
                            h2 = AnalyseParaName(ParaModus, 0) + "," + .TextMatrix(i, 3)
                            l& = WritePrivateProfileString("Felder", sKey$, h2$, WINPFLEG_APO)
                            FeldAnzeige(ind2) = .TextMatrix(i, 3)
                        End If
                    Else
                        h2 = .TextMatrix(i, 3)
                        sKey$ = "Spalte" + Format(i%, "00")
                        l& = WritePrivateProfileString(sSection$, sKey$, h2$, WINPFLEG_APO)
                    End If
                    
                End If
                
                Exit For
            End If
        Next j
    Next i
End With

'For k% = 1 To (AnzAuswahlPara - 1)
'    h$ = CStr(AuswahlParaId(k)) + ";" + AuswahlParaName(k)
'    If (AuswahlParaKey(k) <> "") Then
'        h = h + ";" + AuswahlParaKey(k)
'    End If
'
'    sKey$ = "Feld" + Format(k%, "00")
'    l& = WritePrivateProfileString(sSection$, sKey$, h$, WINPFLEG_APO)
'Next k%

h$ = ""
Do
    If (k% > 100) Then
        Exit Do
    End If

    sKey$ = "Feld" + Format(k%, "00")
    l& = WritePrivateProfileString(sSection$, sKey$, h$, WINPFLEG_APO)
    k% = k% + 1
Loop

SpeicherAnalyseDefinition = True

Call DefErrPop
End Function




