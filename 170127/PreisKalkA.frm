VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{FE0065C0-1B7B-11CF-9D53-00AA003C9CB6}#1.1#0"; "COMCT232.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Begin VB.Form frmPreisKalkA 
   Caption         =   "Kalkulations-Tabellen"
   ClientHeight    =   7620
   ClientLeft      =   60
   ClientTop       =   585
   ClientWidth     =   8610
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7620
   ScaleWidth      =   8610
   Begin VB.PictureBox picAnimationBack 
      Appearance      =   0  '2D
      BackColor       =   &H80000018&
      ForeColor       =   &H80000008&
      Height          =   2040
      Left            =   960
      ScaleHeight     =   2010
      ScaleWidth      =   4065
      TabIndex        =   11
      Top             =   3720
      Visible         =   0   'False
      Width           =   4095
      Begin ComCtl2.Animation aniAnimation 
         Height          =   1095
         Left            =   2280
         TabIndex        =   12
         Top             =   840
         Width           =   1095
         _ExtentX        =   1931
         _ExtentY        =   1931
         _Version        =   327681
         Center          =   -1  'True
         BackColor       =   -2147483624
         FullWidth       =   73
         FullHeight      =   73
      End
      Begin VB.Label lblAnimation 
         Alignment       =   2  'Zentriert
         BackColor       =   &H80000018&
         Caption         =   "Aufgabe wird bearbeitet ..."
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   20.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   495
         Left            =   120
         TabIndex        =   13
         Top             =   240
         Width           =   5355
      End
   End
   Begin VB.CommandButton cmdF5 
      Caption         =   "Entfernen (F5)"
      Height          =   450
      Left            =   7080
      TabIndex        =   3
      Top             =   6000
      Visible         =   0   'False
      Width           =   1200
   End
   Begin VB.CommandButton cmdF2 
      Caption         =   "Edit (F2)"
      Height          =   450
      Left            =   5640
      TabIndex        =   2
      Top             =   6000
      Visible         =   0   'False
      Width           =   1200
   End
   Begin VB.CommandButton cmdEsc 
      Cancel          =   -1  'True
      Caption         =   "ESC"
      Height          =   450
      Left            =   2280
      TabIndex        =   5
      Top             =   6240
      Width           =   1200
   End
   Begin VB.CommandButton cmdOk 
      Caption         =   "OK"
      Default         =   -1  'True
      Height          =   450
      Left            =   840
      TabIndex        =   4
      Top             =   6240
      Width           =   1200
   End
   Begin TabDlg.SSTab tabOptionen 
      Height          =   6765
      Left            =   360
      TabIndex        =   6
      Top             =   360
      Width           =   10380
      _ExtentX        =   18309
      _ExtentY        =   11933
      _Version        =   393216
      Style           =   1
      Tab             =   1
      TabHeight       =   520
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      TabCaption(0)   =   "&1 - PK-Schemata"
      TabPicture(0)   =   "PreisKalkA.frx":0000
      Tab(0).ControlEnabled=   0   'False
      Tab(0).Control(0)=   "fmeWuOptionen(0)"
      Tab(0).ControlCount=   1
      TabCaption(1)   =   "&2 - Aufschläge für Ergänzungssortiment"
      TabPicture(1)   =   "PreisKalkA.frx":001C
      Tab(1).ControlEnabled=   -1  'True
      Tab(1).Control(0)=   "fmeWuOptionen(1)"
      Tab(1).Control(0).Enabled=   0   'False
      Tab(1).ControlCount=   1
      TabCaption(2)   =   "&3 - FAP"
      TabPicture(2)   =   "PreisKalkA.frx":0038
      Tab(2).ControlEnabled=   0   'False
      Tab(2).Control(0)=   "fmeWuOptionen(2)"
      Tab(2).ControlCount=   1
      Begin VB.Frame fmeWuOptionen 
         Caption         =   "Frame1"
         Height          =   3015
         Index           =   2
         Left            =   -74520
         TabIndex        =   9
         Top             =   1080
         Width           =   7215
         Begin MSFlexGridLib.MSFlexGrid flxOptionen 
            Height          =   720
            Index           =   2
            Left            =   1800
            TabIndex        =   10
            Top             =   1200
            Width           =   3375
            _ExtentX        =   5953
            _ExtentY        =   1270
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
      End
      Begin VB.Frame fmeWuOptionen 
         Caption         =   "Frame1"
         Height          =   3015
         Index           =   1
         Left            =   480
         TabIndex        =   7
         Top             =   720
         Width           =   7215
         Begin MSFlexGridLib.MSFlexGrid flxOptionen 
            Height          =   720
            Index           =   1
            Left            =   1800
            TabIndex        =   8
            Top             =   1200
            Width           =   3375
            _ExtentX        =   5953
            _ExtentY        =   1270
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
      End
      Begin VB.Frame fmeWuOptionen 
         Caption         =   "Frame1"
         Height          =   3015
         Index           =   0
         Left            =   -74400
         TabIndex        =   1
         Top             =   540
         Width           =   7215
         Begin MSFlexGridLib.MSFlexGrid flxOptionen 
            Height          =   720
            Index           =   0
            Left            =   1800
            TabIndex        =   0
            Top             =   1200
            Width           =   3375
            _ExtentX        =   5953
            _ExtentY        =   1270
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
      End
   End
End
Attribute VB_Name = "frmPreisKalkA"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim FapStr$(2)

Private Type FapStruct
    FAPvon As Double
    FAPbis As Double
    Typ As Byte
    Aufschlag As Double
    AEPVon As Double
    AEPBis As Double
End Type
Dim FapPara(20) As FapStruct
Dim AnzFapRecs%

Private Const DefErrModul = "PREISKALKA.FRM"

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
        
If (tabOptionen.Tab = 0) Then
    frmPkEdit.Show 1
Else
    Call FAPAlleKalk
End If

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
Dim i%, start%, hTab%

hTab% = tabOptionen.Tab
If (hTab% = 2) Then
    Call FAPImport
Else
    With flxOptionen(hTab%)
        start% = 0
        If (hTab% = 0) Then start% = 1
        For i% = start% To (.Cols - 1)
            .TextMatrix(.row, i%) = ""
        Next i%
        cmdF2.Enabled = (Trim(.TextMatrix(.row, 1)) <> "")
    End With
End If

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
Dim i%, j%, l%, hTab%, row%, col%, Anzgefunden%, ind%, gef%(19)
Dim uhr%, st%, min%, MultiAuswahl%, LiefGef%, BmMulti%
Dim h$, h2$, s$, BetrLief$, Lief2$

If (ActiveControl.Name = cmdOk.Name) Then
    Call AuslesenFlexKontrollen
    Call SpeicherIniPkSchema
    Call SpeicherEsvdaAufschläge
    Call FAPSpeichern

    Unload Me
ElseIf (ActiveControl.Name = flxOptionen(0).Name) Then
    If (ActiveControl.col = 2) Then
        Call EditOptionenLst
    Else
        Call EditOptionenTxt
    End If
End If

Call DefErrPop
End Sub

Private Sub flxOptionen_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("flxOptionen_KeyDown")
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

If (KeyCode = vbKeyF2) Then
    cmdF2.Value = True
ElseIf (KeyCode = vbKeyF5) Then
    cmdF5.Value = True
End If

Call DefErrPop
End Sub

Private Sub flxOptionen_KeyPress(Index As Integer, KeyAscii As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("flxOptionen_KeyPress")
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

'If (KeyAscii = Asc("<")) Then
'    cmdChange(0).Value = True
'ElseIf (KeyAscii = Asc(">")) Then
'    cmdChange(1).Value = True
'End If

Call DefErrPop
End Sub

Private Sub flxOptionen_RowColChange(Index As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("flxOptionen_RowColChange")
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

With flxOptionen(Index)
    cmdF2.Enabled = (Trim(.TextMatrix(.row, 1)) <> "")
End With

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
Dim i%, j%, l%, k%, lInd%, wi%, MaxWi%, spBreite%, ind%
Dim Breite1%, Breite2%, Hoehe1%, Hoehe2%
Dim h$, h2$, FormStr$


FapStr$(0) = "Aufschlag (%)"
FapStr$(1) = "Einkaufspreis"
FapStr$(2) = "Aufschlag (EUR)"

Call wpara.InitFont(Me)

Call InitAnimation

Hoehe2% = 0
Breite2% = 0

tabOptionen.Left = wpara.LinksX
tabOptionen.Top = wpara.TitelY

For j% = 0 To 2
    With flxOptionen(j%)
        .Rows = 11
        .Cols = 3
        .FixedRows = 1
        .FixedCols = 1
        
        If (j% = 1) Then
            .Rows = 8
        ElseIf (j% = 2) Then
            .Cols = 6
        End If
        
        .Top = 3 * wpara.TitelY
        .Left = wpara.LinksX
        .Height = .RowHeight(0) * .Rows + 90
        
        If (j% = 0) Then
            FormStr$ = "^Nr|<Name des KalkulationsSchemas"
        ElseIf (j% = 1) Then
            FormStr$ = "<Artikelgruppe|>Aufschlag in %"
        Else
            FormStr$ = "^Nr|>Obergrenze FAP|^Typ||>Wert"
        End If
        FormStr$ = FormStr$ + "|^ "
       
        .FormatString = FormStr$
        .Rows = .FixedRows
        .SelectionMode = flexSelectionByRow
    End With
Next j%
        


Font.Bold = False   ' True

tabOptionen.Tab = 0
With flxOptionen(0)
    .Width = TextWidth(String(40, "W")) + 90
    .ColWidth(0) = TextWidth("9999")
    .ColWidth(1) = 0
    .ColWidth(2) = 0

    spBreite% = 0
    For i% = 0 To (.Cols - 2)
        spBreite% = spBreite% + .ColWidth(i%)
    Next i%
    .ColWidth(1) = .Width - spBreite% - 90
End With

tabOptionen.Tab = 1
With flxOptionen(1)
    .Width = TextWidth(String(30, "W")) + 90
    .ColWidth(0) = TextWidth(String(20, "W"))
    .ColWidth(1) = 0
    .ColWidth(2) = 0

    spBreite% = 0
    For i% = 0 To (.Cols - 2)
        spBreite% = spBreite% + .ColWidth(i%)
    Next i%
    .ColWidth(1) = .Width - spBreite% - 90
End With

tabOptionen.Tab = 2
With flxOptionen(2)
    .Width = TextWidth(String(40, "W")) + 90
    .ColWidth(0) = TextWidth("9999")
    .ColWidth(1) = .Width / 4
    .ColWidth(2) = 0    'TextWidth(String(15, "X"))
    .ColWidth(3) = 0
    .ColWidth(4) = .Width / 4   'TextWidth(String(15, "9"))
    .ColWidth(5) = wpara.FrmScrollHeight

    spBreite% = 0
    For i% = 0 To (.Cols - 1)
        spBreite% = spBreite% + .ColWidth(i%)
    Next i%
    .ColWidth(2) = .Width - spBreite% - 90
End With

'''''''''''''''''''''''''''''''''

Call HoleIniPkSchema
   
Call OptionenBefuellen
Call FAPBefuellen
'

fmeWuOptionen(0).Left = wpara.LinksX
fmeWuOptionen(0).Top = 3 * wpara.TitelY ' 900


Font.Name = wpara.FontName(1)
Font.Size = wpara.FontSize(1)

cmdF2.Width = TextWidth(cmdF5.Caption) + 150
cmdF2.Height = wpara.ButtonY
cmdF2.Left = tabOptionen.Left + fmeWuOptionen(0).Left + flxOptionen(0).Left + flxOptionen(0).Width + 150
cmdF2.Top = tabOptionen.Top + fmeWuOptionen(0).Top + flxOptionen(0).Top

Hoehe1% = flxOptionen(0).Top + flxOptionen(0).Height + 180
Hoehe2% = Hoehe1%

Breite1% = cmdF2.Left + cmdF2.Width + wpara.LinksX - tabOptionen.Left
Breite2% = Breite1%

'------------------------
''''''''''''''''''''''''''''


With fmeWuOptionen(0)
    .Left = wpara.LinksX
    .Top = 3 * wpara.TitelY ' 900
    
    If (Hoehe1% > Hoehe2%) Then
        .Height = Hoehe1%
    Else
        .Height = Hoehe2%
    End If
    If (Breite1% > Breite2%) Then
        .Width = Breite1%
    Else
        .Width = Breite2%
    End If
    
    .Caption = ""
End With
For i% = 1 To 2
    With fmeWuOptionen(i%)
        .Left = fmeWuOptionen(0).Left
        .Top = fmeWuOptionen(0).Top
        .Width = fmeWuOptionen(0).Width
        .Height = fmeWuOptionen(0).Height
        .Caption = ""
    End With
Next i%

With tabOptionen
    .Width = fmeWuOptionen(0).Left + fmeWuOptionen(0).Width + 2 * wpara.LinksX
    .Height = fmeWuOptionen(0).Top + fmeWuOptionen(0).Height + wpara.TitelY
End With


cmdF5.Width = cmdF2.Width
cmdF5.Height = cmdF2.Height
cmdF5.Left = cmdF2.Left
cmdF5.Top = cmdF2.Top + cmdF2.Height + 90

cmdOk.Top = tabOptionen.Top + tabOptionen.Height + 150
cmdEsc.Top = cmdOk.Top

Me.Width = tabOptionen.Width + 2 * wpara.LinksX

cmdOk.Width = wpara.ButtonX
cmdOk.Height = wpara.ButtonY
cmdEsc.Width = wpara.ButtonX
cmdEsc.Height = wpara.ButtonY
cmdOk.Left = (Me.Width - (cmdOk.Width * 2 + 300)) / 2
cmdEsc.Left = cmdOk.Left + cmdEsc.Width + 300

Me.Height = cmdOk.Top + cmdOk.Height + wpara.TitelY + 90 + wpara.FrmCaptionHeight

Breite1% = frmAction.Left + (frmAction.Width - Me.Width) / 2
If (Breite1% < 0) Then Breite1% = 0
Me.Left = Breite1%
Hoehe1% = frmAction.Top + (frmAction.Height - Me.Height) / 2
If (Hoehe1% < 0) Then Hoehe1% = 0
Me.Top = Hoehe1%


tabOptionen.Tab = 0
Call TabDisable
fmeWuOptionen(0).Visible = True
cmdF2.Visible = True
cmdF5.Visible = True

Call DefErrPop
End Sub

Private Sub tabOptionen_Click(PreviousTab As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("tabOptionen_Click")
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
If (tabOptionen.Visible = False) Then Call DefErrPop: Exit Sub

Call TabDisable
Call TabEnable(tabOptionen.Tab)

'Select Case tabOptionen.Tab
'    Case 0
'        flxOptionen(0).SetFocus
'    Case 1
'        flxOptionen(1).SetFocus
'    Case 2
'        flxOptionen(2).SetFocus
'    Case 3
'        txtOptionenAutomatik(0).SetFocus
'End Select

Call DefErrPop
End Sub

Sub OptionenBefuellen()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("OptionenBefuellen")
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
Dim i%, j%, k%, l%, ind%
Dim h$, h2$, h3$

For j% = 0 To 1
    With flxOptionen(j%)
        .Rows = 1
        If (j% = 0) Then
            For i% = 1 To MAX_PK
                h$ = Str$(i%)
                h$ = h$ + vbTab + Trim(PkNamen$(i%))
                .AddItem h$
            Next i%
            .Rows = MAX_PK + 1
        ElseIf (j% = 1) Then
            For i% = 0 To 6
                If (EsvdaAufschläge#(i%) - Int(EsvdaAufschläge#(i%))) > 0 Then
                    h2$ = Format(EsvdaAufschläge#(i%), "0.00")
                Else
                    h2$ = Format(EsvdaAufschläge#(i%), "0")
                End If
                h$ = EsvdaNamen$(i%) + vbTab + h2$
                .AddItem h$
            Next i%
        Else
        End If
            
        .FillStyle = flexFillRepeat
        .row = .FixedRows
        .col = .FixedCols
        .RowSel = .Rows - 1
        .ColSel = .Cols - 1
        .CellBackColor = vbWhite
        .FillStyle = flexFillSingle
        
        .row = .FixedRows
        .col = .FixedCols
        .ColSel = .Cols - 1
    End With
Next j%

Call DefErrPop
End Sub

Sub FAPBefuellen()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("FAPBefuellen")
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
Dim i%, j%, k%, l%, ind%
Dim dVon#
Dim h$, h2$, h3$
Dim iRec As Recordset

AnzFapRecs% = 0
dVon# = 0
flxOptionen(2).Rows = 1

SQLStr$ = "SELECT * FROM Parameter ORDER BY Bis"
Set iRec = FapDB.OpenRecordset(SQLStr$)
For i% = 1 To 20
    h$ = Format(i%, "0")
    
    If (iRec.EOF) Then
    Else
        With FapPara(AnzFapRecs%)
            .FAPvon = dVon#
            .FAPbis = iRec!bis
            .Typ = iRec!Typ
            
            If (.Typ = 3) Then
                .Aufschlag = iRec!Aufschlag
                .AEPVon = .FAPvon + .Aufschlag
                .AEPBis = .FAPbis + .Aufschlag
            ElseIf (.Typ = 2) Then
                .Aufschlag = iRec!Aufschlag
                .AEPVon = .Aufschlag
                .AEPBis = .Aufschlag
            Else
                .Aufschlag = 1 + FNX(iRec!Aufschlag / 100#)
                .AEPVon = .FAPvon * .Aufschlag
                .AEPBis = .FAPbis * .Aufschlag
            End If
            
            dVon# = FNX(.FAPbis + 0.01)
            AnzFapRecs% = AnzFapRecs% + 1
        End With
        
        h$ = h$ + vbTab + Format(iRec!bis, "### ##0.00")
        
        h$ = h$ + vbTab
        If (iRec!Typ > 0) Then
            h$ = h$ + FapStr$(iRec!Typ - 1)
        End If
        
        h$ = h$ + vbTab + Format(iRec!Typ, "0")
        h$ = h$ + vbTab + Format(iRec!Aufschlag, "### ##0.00")
    End If
    flxOptionen(2).AddItem h$
    
    If (iRec.EOF) Then
    Else
        iRec.MoveNext
    End If
Next i%
    
With flxOptionen(2)
    .FillStyle = flexFillRepeat
    .row = .FixedRows
    .col = .FixedCols
    .RowSel = .Rows - 1
    .ColSel = .Cols - 1
    .CellBackColor = vbWhite
    .FillStyle = flexFillSingle
    
    .SelectionMode = flexSelectionFree
    
    .row = .FixedRows
    .col = .FixedCols
'    .ColSel = .Cols - 1
End With

Call DefErrPop
End Sub

Sub FAPSpeichern()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("FAPSpeichern")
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
Dim i%, iTyp%
Dim dBis#, dAufschlag#

SQLStr$ = "DELETE * FROM Parameter"
FapDB.Execute (SQLStr$)

Set FapParaRec = FapDB.OpenRecordset("Parameter", dbOpenTable)
FapParaRec.Index = "Bis"

With flxOptionen(2)
    For i% = .FixedRows To (.Rows - 1)
        dBis# = xVal(.TextMatrix(i%, 1))
        iTyp% = xVal(.TextMatrix(i%, 3))
        dAufschlag# = xVal(.TextMatrix(i%, 4))
        
        If (dBis# > 0) And (iTyp% > 0) And (dAufschlag# > 0) Then
            FapParaRec.AddNew
            FapParaRec!bis = dBis#
            FapParaRec!Typ = iTyp%
            FapParaRec!Aufschlag = dAufschlag#
            FapParaRec.Update
        End If
    Next i%
End With

Call DefErrPop
End Sub

Sub FAPAlleKalk()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("FAPAlleKalk")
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
Dim i%, j%, k%, l%, ind%, ErstMax%
Dim dVon#, dAep#, dFap#
Dim h$, h2$, h3$
Dim iRec As Recordset

If (MessageBox("FAP für ALLE Lagerartikel NEU kalkulieren?", vbQuestion Or vbYesNo Or vbDefaultButton2) <> vbYes) Then
    Call DefErrPop: Exit Sub
End If

Call StartAnimation(Me, "FAPs werden kalkuliert ...")

ast.GetFirstRecord
ErstMax% = ast.ErstMax

For i% = 1 To ErstMax%
    ast.GetRecord (i% + 1)
    dAep# = ast.Aep
    If (dAep# > 0) Then
        dFap# = 0
        For j% = 1 To AnzFapRecs%
            With FapPara(j% - 1)
                If (dAep# >= .AEPVon) And (dAep# <= .AEPBis) Then
                    If (.Typ = 3) Then
                        dFap# = dAep - .Aufschlag
                    ElseIf (.Typ = 2) Then
                        dFap# = .FAPbis
                    Else
                        dFap# = dAep / .Aufschlag
                    End If
                    dFap# = FNX(dFap#)
                    Exit For
                End If
            End With
        Next j%
        
        If (dFap# > 0) Then
            SQLStr$ = "SELECT * FROM FAP WHERE Pzn='" + ast.pzn + "'"
            Set FapRec = FapDB.OpenRecordset(SQLStr$)
            If (FapRec.RecordCount > 0) Then
                FapRec.Edit
            Else
                FapRec.AddNew
            End If
            FapRec!pzn = ast.pzn
            FapRec!fap = dFap#
            FapRec.Update
        End If
    End If
Next i%
    
Call StopAnimation(Me)

Call DefErrPop
End Sub

Sub FAPImport()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("FAPImport")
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
Dim i%, j%, k%, l%, ind%, ErstMax%, FAP_PZN%
Dim DateiMax&
Dim dVon#, dAep#, dFap#
Dim h$, h2$, h3$
Dim iRec As Recordset

If (MessageBox("Alle FAPs aus der DOS-FAP-Datei importieren?", vbQuestion Or vbYesNo Or vbDefaultButton2) <> vbYes) Then
    Call DefErrPop: Exit Sub
End If

Call StartAnimation(Me, "FAPs werden importiert ...")

If (Dir("fappzn.dat") <> "") Then
    FAP_PZN% = FileOpen("fappzn.dat", "R")
    
    Get #FAP_PZN%, , fapErst
    DateiMax& = fapErst.ErstMax
    For i% = 1 To DateiMax&
        Get #FAP_PZN%, , fap
        
        dFap# = fap.fap
        Call DxToIEEEd(dFap#)
        
        If (dFap# > 0) Then
            SQLStr$ = "SELECT * FROM FAP WHERE Pzn='" + fap.pzn + "'"
            Set FapRec = FapDB.OpenRecordset(SQLStr$)
            If (FapRec.RecordCount > 0) Then
                FapRec.Edit
            Else
                FapRec.AddNew
            End If
            FapRec!pzn = fap.pzn
            FapRec!fap = dFap#
            FapRec.Update
        End If
    Next i%
    
    Close #FAP_PZN%
End If
    
Call StopAnimation(Me)

Call DefErrPop
End Sub

Private Sub flxOptionen_DblClick(Index As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("flxOptionen_DblClick")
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

Call cmdOk_Click

Call DefErrPop
End Sub

Private Sub AuslesenFlexKontrollen()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("AuslesenFlexKontrollen")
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
Dim i%, j%, k%, ind%
Dim h$, Send$, BetrLief$, Lief2$, BetrTage$, tag$, Aktiv$

For i% = 0 To MAX_PK
    PkNamen$(i%) = ""
Next i%

With flxOptionen(0)
    For i% = 1 To (.Rows - 1)
        PkNamen$(i%) = Trim(.TextMatrix(i%, 1))
    Next i%
End With

With flxOptionen(1)
    For i% = 1 To (.Rows - 1)
        EsvdaAufschläge(i% - 1) = xVal(Trim(.TextMatrix(i%, 1)))
    Next i%
End With

Call DefErrPop
End Sub

Sub TabDisable()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("TabDisable")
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

For i% = 0 To 2
    fmeWuOptionen(i%).Visible = False
Next i%

cmdF2.Visible = False
cmdF5.Visible = False

Call DefErrPop
End Sub

Sub TabEnable(hTab%)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("TabEnable")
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

fmeWuOptionen(hTab%).Visible = True

flxOptionen(hTab%).Visible = True
flxOptionen(hTab%).SetFocus
If (hTab% = 0) Then
    flxOptionen(hTab%).col = 1
    cmdF2.Visible = True
    cmdF2.Caption = "Edit (F2)"
    cmdF5.Visible = True
    cmdF5.Caption = "Entfernen (F5)"
ElseIf (hTab% = 2) Then
    cmdF2.Visible = True
    cmdF2.Caption = "NeuKalk (F2)"
    cmdF5.Visible = True
    cmdF5.Caption = "Import (F5)"
End If

Call DefErrPop
End Sub

Sub EditOptionenTxt()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("EditOptionenTxt")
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
Dim i%, hTab%, row%, col%, aRow%, uhr%, st%, min%, iZeilenTyp%
Dim s$, h$

hTab% = tabOptionen.Tab
row% = flxOptionen(hTab%).row
If (hTab% = 2) Then
    col% = flxOptionen(hTab%).col
Else
    col% = 1    'flxOptionen(hTab%).col
End If
                
EditModus% = 1
If (hTab% > 0) Then
    EditModus% = 4
End If

With flxOptionen(hTab%)
    aRow% = .row
    .row = 0
    .CellFontBold = True
    .row = aRow%
End With
            
With frmEdit.txtEdit
    .MaxLength = 0
    h$ = flxOptionen(hTab%).TextMatrix(row%, col%)
    .text = h$
    
    Load frmEdit
    
    With frmEdit
        .Left = tabOptionen.Left + fmeWuOptionen(hTab%).Left + flxOptionen(hTab%).Left + flxOptionen(hTab%).ColPos(col%) + 45
        .Left = .Left + Me.Left + wpara.FrmBorderHeight
        .Top = tabOptionen.Top + fmeWuOptionen(hTab%).Top + flxOptionen(hTab%).Top + (row% - flxOptionen(hTab%).TopRow + 1) * flxOptionen(hTab%).RowHeight(0)
        .Top = .Top + Me.Top + wpara.FrmBorderHeight + wpara.FrmCaptionHeight
        .Width = flxOptionen(hTab%).ColWidth(col%)
        .Height = frmEdit.txtEdit.Height 'flxarbeit(0).RowHeight(1)
    End With
    With frmEdit.txtEdit
        .Width = frmEdit.ScaleWidth
'            .Height = frmEdit.ScaleHeight
        .Left = 0
        .Top = 0
        .BackColor = vbWhite
        .Visible = True
    End With
    
    
    frmEdit.Show 1
    
    With flxOptionen(hTab%)
        aRow% = .row
        .row = 0
        .CellFontBold = False
        .row = aRow%
    End With
            

    If (EditErg%) Then

'        h$ = UCase$(Trim$(EditTxt$))
        h$ = Trim$(EditTxt$)
        
        With flxOptionen(hTab%)
            .TextMatrix(row%, col%) = h$
            cmdF2.Enabled = (Trim(.TextMatrix(.row, col%)) <> "")

            If (.col < .Cols - 2) Then .col = .col + 1
            If (.col < .Cols - 2) And (.ColWidth(.col) = 0) Then .col = .col + 1
        End With
    End If

End With

Call DefErrPop
End Sub

Sub EditOptionenLst()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("EditOptionenLst")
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
Dim i%, hTab%, row%, col%, xBreit%, ind%, aRow%
Dim s$, h$

hTab% = tabOptionen.Tab
row% = flxOptionen(hTab%).row
col% = flxOptionen(hTab%).col
s$ = RTrim$(flxOptionen(hTab%).TextMatrix(row%, 0))

xBreit% = False
                
With flxOptionen(hTab%)
    aRow% = .row
    .row = 0
    .CellFontBold = True
    .row = aRow%
End With
            

With frmEdit.lstEdit
    .Clear
    For i% = 1 To 3
        .AddItem FapStr$(i% - 1) + Space$(100) + Str$(i%)
    Next i%

    .ListIndex = 0
    ind% = Val(flxOptionen(hTab%).TextMatrix(row%, col% + 1))
    If (ind% > 0) Then
        .ListIndex = ind% - 1
    End If
End With
    
Load frmEdit
    
With frmEdit
    .Left = tabOptionen.Left + fmeWuOptionen(hTab%).Left + flxOptionen(hTab%).Left + flxOptionen(hTab%).ColPos(col%) + 45
    .Left = .Left + Me.Left + wpara.FrmBorderHeight
    .Top = tabOptionen.Top + fmeWuOptionen(hTab%).Top + flxOptionen(hTab%).Top + (row% - flxOptionen(hTab%).TopRow + 1) * flxOptionen(hTab%).RowHeight(0)
    .Top = .Top + Me.Top + wpara.FrmBorderHeight + wpara.FrmCaptionHeight
    .Width = flxOptionen(hTab%).ColWidth(col%)
    .Height = flxOptionen(hTab%).RowHeight(0) * 3
End With
With frmEdit.lstEdit
    .Height = frmEdit.ScaleHeight
    frmEdit.Height = .Height
    .Width = frmEdit.ScaleWidth
    .Left = 0
    .Top = 0
    
    .Visible = True
End With
    
frmEdit.Show 1
    
With flxOptionen(hTab%)
    aRow% = .row
    .row = 0
    .CellFontBold = False
    .row = aRow%
End With
            
If (EditErg%) Then
    h$ = EditTxt$
    With flxOptionen(hTab%)
        .TextMatrix(row%, col%) = Trim(Left$(h$, Len(h$) - 1))
        .TextMatrix(row%, col% + 1) = Right$(h$, 1)
        .col = .col + 2
    End With
End If

Call DefErrPop
End Sub
                         
Sub InitAnimation()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("InitAnimation")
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

With lblAnimation
    .Left = wpara.LinksX
    .Top = wpara.TitelY
    .Width = TextWidth("Parameter werden eingelesen ...") + 300
    .Height = TextHeight("Äg") + 150
End With

With aniAnimation
    .Left = lblAnimation.Left + (lblAnimation.Width - .Width) / 2
    .Top = lblAnimation.Top + lblAnimation.Height + 90
End With

With picAnimationBack
    .Width = lblAnimation.Width + 2 * wpara.LinksX
    .Height = aniAnimation.Top + aniAnimation.Height + 90
End With

Call DefErrPop
End Sub


