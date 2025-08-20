VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form frmArtCave 
   AutoRedraw      =   -1  'True
   Caption         =   "Form1"
   ClientHeight    =   6675
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   9300
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6675
   ScaleWidth      =   9300
   Begin VB.CommandButton cmdOk 
      Caption         =   "OK"
      Default         =   -1  'True
      Height          =   450
      Left            =   1080
      TabIndex        =   10
      Top             =   5160
      Width           =   1200
   End
   Begin VB.CommandButton cmdF6 
      Caption         =   "Drucken (F6)"
      Height          =   450
      Left            =   4920
      TabIndex        =   8
      Top             =   5040
      Width           =   1200
   End
   Begin VB.CommandButton cmdEsc 
      Cancel          =   -1  'True
      Caption         =   "ESC"
      Height          =   450
      Left            =   2880
      TabIndex        =   9
      Top             =   5280
      Width           =   1200
   End
   Begin MSFlexGridLib.MSFlexGrid flxArtCave 
      Height          =   600
      Index           =   0
      Left            =   3000
      TabIndex        =   1
      Top             =   0
      Width           =   2895
      _ExtentX        =   5106
      _ExtentY        =   1058
      _Version        =   393216
      Rows            =   0
      Cols            =   0
      FixedRows       =   0
      FixedCols       =   0
      BackColor       =   -2147483633
      BackColorBkg    =   -2147483633
      ScrollTrack     =   -1  'True
      FocusRect       =   0
      GridLines       =   0
      ScrollBars      =   2
      SelectionMode   =   1
   End
   Begin MSFlexGridLib.MSFlexGrid flxArtCave 
      Height          =   600
      Index           =   1
      Left            =   3000
      TabIndex        =   3
      Top             =   720
      Width           =   2895
      _ExtentX        =   5106
      _ExtentY        =   1058
      _Version        =   393216
      Rows            =   0
      Cols            =   0
      FixedRows       =   0
      FixedCols       =   0
      BackColor       =   -2147483633
      BackColorBkg    =   -2147483633
      ScrollTrack     =   -1  'True
      FocusRect       =   0
      GridLines       =   0
      ScrollBars      =   2
      SelectionMode   =   1
   End
   Begin MSFlexGridLib.MSFlexGrid flxArtCave 
      Height          =   600
      Index           =   2
      Left            =   3000
      TabIndex        =   5
      Top             =   1680
      Width           =   2895
      _ExtentX        =   5106
      _ExtentY        =   1058
      _Version        =   393216
      Rows            =   0
      Cols            =   0
      FixedRows       =   0
      FixedCols       =   0
      BackColor       =   -2147483633
      BackColorBkg    =   -2147483633
      ScrollTrack     =   -1  'True
      FocusRect       =   0
      GridLines       =   0
      ScrollBars      =   2
      SelectionMode   =   1
   End
   Begin MSFlexGridLib.MSFlexGrid flxArtCave 
      Height          =   600
      Index           =   3
      Left            =   3120
      TabIndex        =   7
      Top             =   2520
      Width           =   2895
      _ExtentX        =   5106
      _ExtentY        =   1058
      _Version        =   393216
      Rows            =   0
      Cols            =   0
      FixedRows       =   0
      FixedCols       =   0
      BackColor       =   -2147483633
      BackColorBkg    =   -2147483633
      ScrollTrack     =   -1  'True
      FocusRect       =   0
      GridLines       =   0
      ScrollBars      =   2
      SelectionMode   =   1
   End
   Begin VB.Label lblArtCave 
      Caption         =   "&Alterseinschränkung(en)"
      Height          =   375
      Index           =   3
      Left            =   240
      TabIndex        =   6
      Top             =   2640
      Width           =   1935
   End
   Begin VB.Label lblArtCave 
      Caption         =   "&Allergie(n)"
      Height          =   375
      Index           =   2
      Left            =   120
      TabIndex        =   4
      Top             =   1800
      Width           =   1935
   End
   Begin VB.Label lblArtCave 
      Caption         =   "&Gegenanzeige(n)"
      Height          =   375
      Index           =   1
      Left            =   120
      TabIndex        =   2
      Top             =   840
      Width           =   1935
   End
   Begin VB.Label lblArtCave 
      Caption         =   "&Indikation(en)"
      Height          =   375
      Index           =   0
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   1935
   End
End
Attribute VB_Name = "frmArtCave"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim APTR%, ATXT%, TPTR%, TTXT%, ZPTR%, ZPLT%, UPTR%, UDAT%

Dim buf$

Private Const DefErrModul = "ARTCAVE.FRM"

'Private Sub cmdOk_Click()
''DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
'Call DefErrFnc("cmdOk_Click")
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
'
'With flxKunBezug(0)
'    If (ActiveControl.Name = .Name) Then
'        If (Trim(.TextMatrix(.row, 10) <> "")) Then
'            frmPhCare.Show 1
'        End If
'    End If
'End With
'
'Call DefErrPop
'End Sub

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

'Private Sub cmdF6_Click()
''DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
'Call DefErrFnc("cmdF6_Click")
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
'
'Call InitDruckBezüge(True)
'
'Call DefErrPop
'End Sub


Private Sub flxArtCave_RowColChange(Index As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("flxArtCave_RowColChange")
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

'If (Index = 0) Then
'    If (flxKunBezug(0).Visible) And (flxKunBezug(0).Redraw) Then
'        Call KunBezugKurzInfo
'    End If
'End If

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

'If (KeyCode = vbKeyF6) Then
'    cmdF6.Value = True
'ElseIf (KeyCode = vbKeyF8) Then
'    cmdF8.Value = True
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
Dim i%, j%, spBreite%, ind%, iAnzZeilen%, RowHe%, bis%, bis2%, wi%, MaxWi%
Dim sp&
Dim h$, h2$

Call wpara.InitFont(Me)

Width = frmArtStamm.ScaleWidth - (450 * wpara.BildFaktor)
Height = frmArtStamm.ScaleHeight - (450 * wpara.BildFaktor)
Top = (Screen.Height - Height) / 2
Left = (Screen.Width - Width) / 2

h$ = "CAVE-Information für PZN " + Trim(frmArtStamm.lblHeaderWert(0).Caption)
h$ = h$ + "  -  " + Trim(frmArtStamm.lblHeaderWert(1).Caption)
Caption = h$

For j% = 0 To 3
    With flxArtCave(j%)
        .Top = wpara.TitelY
        .Left = wpara.LinksX
        
        
        For i% = .Font.Size To 5 Step -1
            Font.Size = i%
            If (TextWidth(String(110, "X")) < Width) Then
                Exit For
            End If
        Next i%
        .Font.Size = Font.Size
        
        .Rows = 2
        RowHe% = .RowHeight(0)
        .Height = 5 * RowHe% + 90
        
        .Cols = 8
        .Rows = 2
        .FormatString = ">DefId|>SynId|<Text|||||"
        .FixedRows = 0
        .Rows = 0
            
    '    Font.Bold = True
        .ColWidth(0) = TextWidth(String(7, "9"))
        .ColWidth(1) = TextWidth(String(4, "9"))
        .ColWidth(2) = TextWidth(String(70, "X"))
        .ColWidth(3) = TextWidth(String(5, "X"))
        .ColWidth(4) = TextWidth(String(5, "X"))
        .ColWidth(5) = TextWidth(String(5, "X"))
        .ColWidth(6) = 0
        .ColWidth(7) = wpara.FrmScrollHeight
    '    Font.Bold = False
        
        spBreite% = 0
        For i% = 0 To (.Cols - 1)
            If (.ColWidth(i%) > 0) Then
                .ColWidth(i%) = .ColWidth(i%) + TextWidth("X")
            End If
            spBreite% = spBreite% + .ColWidth(i%)
        Next i%
        .Width = spBreite% + 90
        
        .SelectionMode = flexSelectionByRow
        .HighLight = flexHighlightWithFocus
    End With
Next j%
    
Font.Bold = False   ' True

MaxWi% = 0
For i% = 0 To 3
    lblArtCave(i%).Left = wpara.LinksX + 150
    wi% = lblArtCave(i%).Width
    If (wi% > MaxWi%) Then
        MaxWi% = wi%
    End If
Next i%
flxArtCave(0).Left = lblArtCave(0).Left + MaxWi% + 105
For i% = 1 To 3
    flxArtCave(i%).Left = flxArtCave(0).Left
Next i%

lblArtCave(0).Top = 2 * wpara.TitelY
flxArtCave(0).Top = lblArtCave(0).Top
For i% = 1 To 3
    lblArtCave(i%).Top = flxArtCave(i% - 1).Top + flxArtCave(i% - 1).Height + 300
    flxArtCave(i%).Top = lblArtCave(i%).Top
Next i%

    
With cmdOk
    .Left = flxArtCave(0).Left + 30
    .Top = flxArtCave(0).Top + 30
    .TabStop = False
    .ZOrder 1
End With

With cmdEsc
    .Top = flxArtCave(3).Top + flxArtCave(3).Height + 300 * wpara.BildFaktor
    .Width = wpara.ButtonX%
    .Height = wpara.ButtonY%
    .Left = flxArtCave(0).Left + flxArtCave(0).Width - .Width
End With

With cmdF6
    .Width = wpara.ButtonX
    .Height = wpara.ButtonY
    .Left = flxArtCave(0).Left
    .Top = cmdEsc.Top
    .Visible = False
End With

Call ArtCaveBefuellen

'bis% = flxKunBezugWerte.Top + flxKunBezugWerte.Height + 90
'bis2% = flxKunBezug(1).Top + flxKunBezug(1).Height + 90
'Line (0, 0)-(Me.ScaleWidth, bis%), wpara.FarbeArbeit, BF
'Line (0, bis%)-(Me.ScaleWidth, bis2%), wpara.FarbeInfo, BF

Call DefErrPop
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("Form_QueryUnload")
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

'kundBezug.CloseDatei

Call DefErrPop
End Sub

'Private Sub KunBezugKurzInfo()
''DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
'Call DefErrFnc("KunBezugKurzInfo")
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
'Dim iRecno&
'Dim h$
'
'With flxKunBezug(0)
'    iRecno& = xVal(.TextMatrix(.row, 0))
'End With
'
'kundBezug.GetRecord (iRecno& + 1)
'
'With flxKunBezug(1)
'    .Redraw = False
'
'    h$ = ""
'    If (kundBezug.pzn <> "9999999") Then
'        h$ = kundBezug.pzn
'    End If
'    .TextMatrix(0, 1) = h$
'
'    .TextMatrix(1, 1) = Format(xVal(kundBezug.preis), "### ##0.00")
'
'    .TextMatrix(0, 3) = kundBezug.wg
'    .TextMatrix(1, 3) = kundBezug.mw
'
'    .TextMatrix(0, 5) = kundBezug.BelegIdx
'
'    h$ = ""
'    If (kundBezug.RezNr > 0) Then
'        If (xVal(kundBezug.RezEan) = 0) Then
'            h$ = Format(kundBezug.RezNr, "0")
'        Else
'            h$ = kundBezug.RezEan
'        End If
'    ElseIf (kundBezug.Gebuehren > 0) Then
'        h$ = "Privatrezept"
'    Else
'        h$ = "Barverkauf"
'    End If
'    .TextMatrix(1, 5) = h$
'
'    .Redraw = True
'End With
'
''  ZKnr% = CVI(bez.ZahlKnr$): ZahlDurch$ = ""
''  If ZKnr% > 0 And ZKnr% <> CVI(bez.Knr$) Then
''    ZahlDurch$ = ", bezahlt durch Kunde Nr." + Str$(ZKnr%)
''  End If
''
''      Print USING; "######.## "; CVD(bez.gebsumme$);
''
''  If Asc(bez.PhCare$) = 1 Then
''    Call FussZeile("[Enter] Werte        Zurck --> beliebige Taste", xm%)
''  Else
''    Call FussZeile("Zurck --> beliebige Taste", xm%)
''  End If
'
'Call DefErrPop
'End Sub
'
Sub ArtCaveBefuellen()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("ArtCaveBefuellen")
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
Dim i%, ind%, geschlecht%, CaveSperrKz%, MivGeschlecht%, MivKrankheit%
Dim MivId&
Dim pzn$, FamId$, h$, h2$, txt$, s$
Dim iRec As Recordset

For i% = 0 To 3
    flxArtCave(i%).Rows = 0
Next i%

With frmArtStamm
    pzn$ = .lblHeaderWert(0).Caption
End With

SQLStr$ = "SELECT * FROM TAXE WHERE PZN = " + pzn$
Set TaxeRec = TaxeDB.OpenRecordset(SQLStr$)
If (TaxeRec.EOF = False) Then
    FamId$ = Trim(TaxeRec!M2)
End If

If (Val(FamId$) = 0) Then
    Call DefErrPop: Exit Sub
End If

CaveSperrKz% = 1
SQLStr$ = "SELECT * FROM FC WHERE FAMID = '" + FamId$ + "'"
Set CaveRec = CaveDB.OpenRecordset(SQLStr$)
If (CaveRec.EOF = False) Then
    CaveSperrKz% = CaveRec!CaveSperrKz
End If

With flxArtCave(0)
    If (CaveSperrKz% = 1) Then
        h$ = vbTab + vbTab + "PZN für CAVE-Check gesperrt!"
        .AddItem h$
    Else
        SQLStr$ = "SELECT *, MIV.MIVID as MivId2 FROM FIN LEFT JOIN MIV"
        SQLStr$ = SQLStr$ + " ON FIN.MIVID = MIV.MIVID"
        SQLStr$ = SQLStr$ + " WHERE FAMID = '" + FamId$ + "'"
        Set CaveRec = CaveDB.OpenRecordset(SQLStr$)
        If (CaveRec.EOF = False) Then
            CaveRec.MoveFirst
            Do
                If (CaveRec.EOF) Then
                    Exit Do
                End If
                
                h$ = Format(CaveRec!definitionsid, "0")
                h$ = h$ + vbTab + Format(CaveRec!synonymid, "0")
                
                txt$ = ""
                SQLStr$ = "SELECT * FROM MIV_SYN WHERE DEFINITIONSID = " + Str$(CaveRec!definitionsid)
                SQLStr$ = SQLStr$ + " AND SYNONYMID = " + Str$(CaveRec!synonymid)
                Set iRec = CaveDB.OpenRecordset(SQLStr$)
                If (iRec.EOF = False) Then
                    txt$ = iRec!Synonym
                End If
                h$ = h$ + vbTab + txt$
                h$ = h$ + vbTab
                h$ = h$ + vbTab
                h$ = h$ + vbTab + Format(CaveRec!geschlecht, "0")
                h$ = h$ + vbTab + Format(CaveRec!geschlecht, "0") + txt$
                
                .AddItem h$
                
        '        MivId& = CaveRec!mivid2
        '        MivGeschlecht% = CaveRec!geschlecht
        '        MivKrankheit% = CaveRec!krankheit
        '        If (MivGeschlecht% = geschlecht%) Or (MivGeschlecht% = 3) Then
        '            IstAtypisch% = 0
        '            Exit Do
        '        End If
                
                CaveRec.MoveNext
            Loop
        End If
        
        If (.Rows = 0) Then
            h$ = vbTab + vbTab + "Keine Indikationen vorhanden!"
            .AddItem h$
        End If
    End If
    
End With


With flxArtCave(1)
    If (CaveSperrKz% = 1) Then
        h$ = vbTab + vbTab + "PZN für CAVE-Check gesperrt!"
        .AddItem h$
    Else
        SQLStr$ = "SELECT *, MIV.MIVID as MivId2 FROM FGA LEFT JOIN MIV"
        SQLStr$ = SQLStr$ + " ON FGA.MIVID = MIV.MIVID"
        SQLStr$ = SQLStr$ + " WHERE FAMID = '" + FamId$ + "'"
        Set CaveRec = CaveDB.OpenRecordset(SQLStr$)
        If (CaveRec.EOF = False) Then
            CaveRec.MoveFirst
            Do
                If (CaveRec.EOF) Then
                    Exit Do
                End If
                
                h$ = Format(CaveRec!definitionsid, "0")
                h$ = h$ + vbTab + Format(CaveRec!synonymid, "0")
                
                txt$ = ""
                SQLStr$ = "SELECT * FROM MIV_SYN WHERE DEFINITIONSID = " + Str$(CaveRec!definitionsid)
                SQLStr$ = SQLStr$ + " AND SYNONYMID = " + Str$(CaveRec!synonymid)
                Set iRec = CaveDB.OpenRecordset(SQLStr$)
                If (iRec.EOF = False) Then
                    txt$ = iRec!Synonym
                End If
                h$ = h$ + vbTab + txt$
                h$ = h$ + vbTab
                h$ = h$ + vbTab
                h$ = h$ + vbTab + Format(CaveRec!Bewertung, "0")
                h$ = h$ + vbTab + Format(CaveRec!Bewertung, "0") + txt$
                
                .AddItem h$
                
        '        MivId& = CaveRec!mivid2
        '        MivGeschlecht% = CaveRec!geschlecht
        '        MivKrankheit% = CaveRec!krankheit
        '        If (MivGeschlecht% = geschlecht%) Or (MivGeschlecht% = 3) Then
        '            IstAtypisch% = 0
        '            Exit Do
        '        End If
                
                CaveRec.MoveNext
            Loop
        End If
        
        If (.Rows = 0) Then
            h$ = vbTab + vbTab + "Keine Indikationen vorhanden!"
            .AddItem h$
        End If
    End If
    
End With



With flxArtCave(3)
    If (CaveSperrKz% = 1) Then
        h$ = vbTab + vbTab + "PZN für CAVE-Check gesperrt!"
        .AddItem h$
    Else
        SQLStr$ = "SELECT * FROM FAL"
        SQLStr$ = SQLStr$ + " WHERE FAMID = '" + FamId$ + "'"
        Set CaveRec = CaveDB.OpenRecordset(SQLStr$)
        If (CaveRec.EOF = False) Then
            CaveRec.MoveFirst
            Do
                If (CaveRec.EOF) Then
                    Exit Do
                End If
                
                h$ = vbTab + vbTab + CaveRec!text
                
                h2$ = ""
                If (CaveRec!UG_VK > 0) Then
                    h2$ = h2$ + Format(CaveRec!UG_VK, "0") + Trim(CaveRec!UG_VK_EINHEIT)
                End If
                If (CaveRec!UG_NK > 0) Then
                    h2$ = h2$ + Format(CaveRec!UG_NK, "0") + Trim(CaveRec!UG_NK_EINHEIT)
                End If
                h$ = h$ + vbTab + h2$
                
                h2$ = ""
                If (CaveRec!OG_VK > 0) Then
                    h2$ = h2$ + Format(CaveRec!OG_VK, "0") + Trim(CaveRec!OG_VK_EINHEIT)
                End If
                If (CaveRec!OG_NK > 0) Then
                    h2$ = h2$ + Format(CaveRec!OG_NK, "0") + Trim(CaveRec!OG_NK_EINHEIT)
                End If
                h$ = h$ + vbTab + h2$
                
                h$ = h$ + vbTab + Format(CaveRec!Bewertung, "0")
                h$ = h$ + vbTab + Format(CaveRec!Bewertung, "0") + txt$
                
                .AddItem h$
                
        '        MivId& = CaveRec!mivid2
        '        MivGeschlecht% = CaveRec!geschlecht
        '        MivKrankheit% = CaveRec!krankheit
        '        If (MivGeschlecht% = geschlecht%) Or (MivGeschlecht% = 3) Then
        '            IstAtypisch% = 0
        '            Exit Do
        '        End If
                
                CaveRec.MoveNext
            Loop
        End If
        
        If (.Rows = 0) Then
            h$ = vbTab + vbTab + "Keine Altersbeschränkung vorhanden!"
            .AddItem h$
        End If
    End If
    
End With


If (EinlesenHuffmanTree% = False) Then
    s$ = para.CdLw + ":\cdinfo\hufftree.dat"
    Call MsgBox("Datei " + s$ + " ist nicht auf der Plattenkopie vorhanden !", vbCritical)
    Call DefErrPop: Exit Sub
End If
Call FlxInhaltsStoffeBefuellen


For i% = 0 To 3
    With flxArtCave(i%)
        If (.Rows > 0) Then
            .row = 0
            .col = 6
            .RowSel = .Rows - 1
            .ColSel = .col
            .Sort = 5
            
            .row = 0
            .col = 0
            .ColSel = .Cols - 1
        End If
    End With
Next i%
    


Call DefErrPop
End Sub


Sub FlxInhaltsStoffeBefuellen()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("FlxInhaltsStoffeBefuellen")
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
Dim i%, j%, iRow%, l%, anz%, p%, AnzInhalt%, InhaltAktiv%, AnzGefunden%
Dim lPtr&, lPtr2&, hrow&, row&, grecno&, ArtikelRecno&
Dim StoffId&
Dim h$, pzn$, SQLStr$, ProgChar$, CDPfad$, M2Nr$, s$, Absatz$, txt$
Dim iRec As Recordset

M2Nr$ = RTrim$(TaxeRec!M2)

ProgChar$ = "F"
Absatz$ = "M2"
CDPfad$ = para.CdLw + ":\cdinfo\" + ProgChar$ + "\" + ProgChar$
h$ = CDPfad$ + "_a.ptr"
APTR% = FileOpen(h$, "R")
h$ = CDPfad$ + "_a.txt"
ATXT% = FileOpen(h$, "R")

l% = Len(M2Nr$)
h$ = "@BEGIN " + Absatz$
lPtr& = 0
Seek #APTR%, 1
Do While Not (EOF(APTR%))
    Get #APTR%, , lPtr&
    Call HolZeile(ATXT%, lPtr& + 1, s$, -1)
    If (Left$(s$, 9) = h$) Then
        Exit Do
    End If
Loop

Do While Not (EOF(APTR%))
    Get #APTR%, , lPtr&
    Call HolZeile(ATXT%, lPtr& + 1, s$, -1)
    If (Left$(s$, 1) = "@") Then
        Call DefErrPop: Exit Sub
    End If
    If ((l% = 0) Or (Left$(s$, 1) = Left$(M2Nr$, 1))) Then
        p% = InStr(s$, "|")
        row& = Val(Mid$(s$, p% + 1, 7))
        anz% = Val(Mid$(s$, p% + 8, 4))
        Exit Do
    End If
Loop

Seek #APTR%, row& * 4 + 1
For j% = 0 To anz%
    Get #APTR%, , lPtr&
    Call HolZeile(ATXT%, lPtr& + 1, s$, -1)
    p% = InStr(s$, "|")
    h$ = Trim$(Left$(s$, p% - 1))
    row& = Val(Mid$(s$, p% + 1, 7))
    anz% = Val(Mid$(s$, p% + 8, 4))
    If ((j% > 0) And ((Left$(s$, 1) = "@") Or (h$ > M2Nr$) Or (l% = 0))) Then
        Exit For
    End If
    hrow& = row&
Next j%

grecno& = hrow&

Close (APTR%)
Close (ATXT%)

'''''''''''''''''''

h$ = CDPfad$ + "_t.ptr"
TPTR% = FileOpen(h$, "R")
h$ = CDPfad$ + "_t.txt"
TTXT% = FileOpen(h$, "R")

Do While True
    Call TtxtZeile(grecno&)
    If (Left$(buf$, 1) = "@") Then
        Call DefErrPop: Exit Sub
    End If
    If ((l% = 0) Or (Left$(buf$, l%) >= Left$(M2Nr$, l%))) Then
        Exit Do
    End If
    grecno& = grecno& + 1
Loop

Close (TPTR%)
Close (TTXT%)


'''''''''''''''''''

h$ = CDPfad$ + "_z.ptr"
ZPTR% = FileOpen(h$, "R")
h$ = CDPfad$ + "_z.plt"
ZPLT% = FileOpen(h$, "R")
    
lPtr& = grecno&
Seek ZPTR%, lPtr& * 4 + 1
Get #ZPTR%, , lPtr&
Get #ZPTR%, , lPtr2&
AnzGefunden% = (lPtr2& - lPtr& - 1) \ 4
   
Seek #ZPLT%, lPtr& + 1
grecno& = lPtr&
Get #ZPLT%, , ArtikelRecno&

Close (ZPTR%)
Close (ZPLT%)

'''''''''''''''''''

h$ = CDPfad$ + "u.ptr"
UPTR% = FileOpen(h$, "R")
h$ = CDPfad$ + "u.dat"
UDAT% = FileOpen(h$, "R")

Seek UPTR%, ArtikelRecno& * 4 + 1
Get #UPTR%, , lPtr&

AnzInhalt% = 0
Seek UDAT%, lPtr& + 1
  
InhaltAktiv% = False
HuffmanInit% = True
Do
    Call Decomp(UDAT%, s$)
    
    h$ = Left$(s$, 2)
    If (s$ = "") Or (InhaltAktiv% And (h$ <> Space$(2))) Then Exit Do
    
    If (h$ = "HA") Then
'        color("Wi");
'        memset(h, ' ', 46);
'        h[46] = '\0';
'        gotoxy(4, 6);
'        cputs(h);
'        gotoxy(4+(46-strlen(s))/2, 6);
'        cputs(&s[4]);
'        color("W");
    ElseIf (h$ = "ST") Then
        InhaltAktiv% = True
        s$ = Mid$(s$, 6)
    ElseIf (InhaltAktiv%) Then
        StoffId& = ModiZeile&(s$)
        
        If (InStr(UCase(s$), "ENTSPR") > 0) Then
        ElseIf (StoffId& > 0) Then
            SQLStr$ = "SELECT *, MIV.MIVID as MivId2 FROM MIV_SI LEFT JOIN MIV"
            SQLStr$ = SQLStr$ + " ON MIV_SI.MIVID = MIV.MIVID"
            SQLStr$ = SQLStr$ + " WHERE STOFFID = " + Str$(StoffId&)
            SQLStr$ = SQLStr$ + " AND BEREICHSKENNUNG = 1"
            Set CaveRec = CaveDB.OpenRecordset(SQLStr$)
            If (CaveRec.EOF = False) Then
                CaveRec.MoveFirst
                Do
                    If (CaveRec.EOF) Then
                        Exit Do
                    End If
                    
                    h$ = Format(CaveRec!definitionsid, "0")
                    h$ = h$ + vbTab + Format(CaveRec!synonymid, "0")
                    
                    txt$ = ""
                    SQLStr$ = "SELECT * FROM MIV_SYN WHERE DEFINITIONSID = " + Str$(CaveRec!definitionsid)
                    SQLStr$ = SQLStr$ + " AND SYNONYMID = " + Str$(CaveRec!synonymid)
                    Set iRec = CaveDB.OpenRecordset(SQLStr$)
                    If (iRec.EOF = False) Then
                        txt$ = iRec!Synonym
                    End If
                    h$ = h$ + vbTab + txt$ + "   <-> " + s$
                    h$ = h$ + vbTab
                    h$ = h$ + vbTab
'                    h$ = h$ + vbTab + Format(CaveRec!Bewertung, "0")
'                    h$ = h$ + vbTab + Format(CaveRec!Bewertung, "0") + txt$
                    h$ = h$ + vbTab
                    h$ = h$ + vbTab + txt$
                    
                    flxArtCave(2).AddItem h$
                    
            '        MivId& = CaveRec!mivid2
            '        MivGeschlecht% = CaveRec!geschlecht
            '        MivKrankheit% = CaveRec!krankheit
            '        If (MivGeschlecht% = geschlecht%) Or (MivGeschlecht% = 3) Then
            '            IstAtypisch% = 0
            '            Exit Do
            '        End If
                    
                    CaveRec.MoveNext
                Loop
            End If
            
            AnzInhalt% = AnzInhalt% + 1
        End If
    End If
Loop

Close (UPTR%)
Close (UDAT%)

Call DefErrPop
End Sub

Sub HolZeile(Handle%, lPtr&, s$, AnzLesen%)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("HolZeile")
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
Dim s2$, lPos&, i%, s2i%

s$ = ""
s2$ = ""
If (lPtr& <> -1) Then
    Seek Handle%, lPtr&
End If
lPos& = Seek(Handle%)

If (AnzLesen% = -1) Then
    AnzLesen% = 200
End If

s2$ = Space$(AnzLesen%)
Get #Handle%, , s2$

i% = InStr(s2$, Chr$(10))
If (i% > 0) Then s$ = Left$(s2$, i% - 2)
'For i% = 1 To AnzLesen%
'    s2i% = Asc(Mid$(s2$, i%, 1))
'    'If ((s2i% = 13) Or (s2i% = 10)) Then
'    If (s2i% = 10) Then
''        s$ = Left$(s2$, i% - 1)
'        s$ = Left$(s2$, i% - 2)
'        Exit For
'    End If
'Next i%

If (AnzLesen% = 200) Then
'    Seek Handle%, lPos& + i% + 2
    Seek Handle%, lPos& + i%
End If

s$ = Trim$(s$)
Call OemToChar(s$, s$)

Call DefErrPop
End Sub

Sub TtxtZeile(lPtr&)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("TtxtZeile")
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
Dim lPtr2&, s$, p%

Seek TPTR%, lPtr& * 4 + 1
Get TPTR%, , lPtr2&
Call HolZeile(TTXT%, lPtr2& + 1, s$, -1)

p% = InStr(s$, "|")
If (p% > 0) Then
    s$ = Left$(s$, p% - 1)
End If

buf$ = s$

Call DefErrPop
End Sub

Function ModiZeile&(s$)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("ModiZeile&")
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
Dim ind%, ind2%
Dim ret&
Dim s2$
  
ret& = 0

ind% = InStr(s$, "#")
If (ind%) Then
    ind2% = InStr(ind% + 1, s$, "#")
    If (ind2%) Then
        ret& = Val(Mid$(s$, ind% + 1, ind2% - ind% - 1))
        s$ = Left$(s$, ind% - 1) + Mid$(s$, ind2% + 1)
    End If
End If

ind% = InStr(s$, "\")
If (ind%) Then
    s$ = Trim(Left$(s$, ind% - 1)) + vbTab + Trim(Mid$(s$, ind% + 1))
End If

ModiZeile& = ret&

Call DefErrPop
End Function


