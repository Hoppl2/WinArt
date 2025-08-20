VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form frmApoMessHistorie 
   Caption         =   "Historie"
   ClientHeight    =   4335
   ClientLeft      =   1650
   ClientTop       =   1545
   ClientWidth     =   4305
   ClipControls    =   0   'False
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4335
   ScaleWidth      =   4305
   Begin VB.CommandButton cmdEsc 
      Cancel          =   -1  'True
      Caption         =   "ESC"
      Height          =   450
      Left            =   1800
      TabIndex        =   1
      Top             =   3600
      Width           =   1200
   End
   Begin MSFlexGridLib.MSFlexGrid flxHistory 
      Height          =   615
      Left            =   960
      TabIndex        =   0
      Top             =   960
      Width           =   1695
      _ExtentX        =   2990
      _ExtentY        =   1085
      _Version        =   393216
      FixedCols       =   0
      BackColor       =   -2147483633
      ForeColorSel    =   -2147483628
      FocusRect       =   0
      HighLight       =   0
      GridLines       =   0
   End
End
Attribute VB_Name = "frmApoMessHistorie"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const DefErrModul = "APOMESSHISTORIE.FRM"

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
Dim i%, j%, l%, k%, lInd%, wi%, MaxWi%, spBreite%, ind%, yDiff%
Dim Breite1%, Breite2%, Hoehe1%, Hoehe2%
Dim h$, h2$, FormStr$

Call InitFont(Me)

Font.Bold = False   ' True

With flxHistory
    .Left = LINKSX
    .Top = TITELY
    
    .Cols = 8
    .Rows = 2
    .FixedRows = 1
    .FormatString = "^Erledigt von|<Datum/Uhrzeit|<Nachricht|^Lac|^POS|^Anzahl|^Absender|"
    .Rows = .FixedRows
    
    .ColWidth(0) = TextWidth(String(10, "X"))
    .ColWidth(1) = TextWidth(String(15, "X"))
    .ColWidth(2) = TextWidth(String(50, "X"))
    .ColWidth(3) = TextWidth(String(4, "X"))
    .ColWidth(4) = TextWidth(String(4, "X"))
    .ColWidth(5) = TextWidth(String(10, "X"))
    .ColWidth(6) = TextWidth(String(10, "X"))
    .ColWidth(7) = FRMSCROLLHEIGHT
    wi% = 0
    For i% = 0 To (.Cols - 1)
        wi% = wi% + .ColWidth(i%)
    Next i%
    .Width = wi% + 90

    .Height = .RowHeight(0) * 16 + 90
    
    .HighLight = flexHighlightNever
    .ScrollBars = flexScrollBarVertical
End With

Me.Width = flxHistory.Left + flxHistory.Width + 2 * LINKSX

With cmdEsc
    .Width = BUTTONX
    .Height = BUTTONY
    .Left = flxHistory.Left + flxHistory.Width - .Width
    .Top = flxHistory.Top + flxHistory.Height + 450
End With

Me.Height = cmdEsc.Top + cmdEsc.Height + TITELY + 90 + 600

Top = (Screen.Height - Height) / 2
Left = (Screen.Width - Width) / 2

Call SetWindowPos(Me.hWnd, -1, 0, 0, 0, 0, 3)

Call HistorieBefuellen

Call DefErrPop
End Sub

Private Sub HistorieBefuellen()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("HistorieBefuellen")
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
Dim LOGBUCH%
Dim h$

LOGBUCH = FileOpen("ApoMess.log", "I")
If (LOGBUCH > 0) Then
    With flxHistory
        Do
            If EOF(LOGBUCH) Then
                Exit Do
            End If
            
            Line Input #LOGBUCH, h$
            .AddItem "Platz " + h$
        Loop
        .Row = .Rows - 1
        .TopRow = .Row
    End With
    Close #LOGBUCH%
End If

Call DefErrPop
End Sub

