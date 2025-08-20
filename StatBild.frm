VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{02B5E320-7292-11CF-93D5-0020AF99504A}#1.0#0"; "MSCHART.OCX"
Begin VB.Form frmStatBild 
   Caption         =   "Form1"
   ClientHeight    =   7785
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   8790
   LinkTopic       =   "Form1"
   ScaleHeight     =   7785
   ScaleWidth      =   8790
   StartUpPosition =   3  'Windows-Standard
   Begin MSFlexGridLib.MSFlexGrid flxInfoZusatz 
      Height          =   780
      Left            =   120
      TabIndex        =   3
      TabStop         =   0   'False
      Top             =   5880
      Width           =   2400
      _ExtentX        =   4233
      _ExtentY        =   1376
      _Version        =   393216
      Rows            =   0
      Cols            =   1
      FixedRows       =   0
      FixedCols       =   0
      BackColor       =   -2147483633
      BackColorBkg    =   -2147483633
      FocusRect       =   0
      HighLight       =   2
      GridLinesFixed  =   1
      ScrollBars      =   2
      SelectionMode   =   1
   End
   Begin VB.ComboBox cboDiagrammTyp 
      Height          =   315
      Left            =   1920
      Style           =   2  'Dropdown-Liste
      TabIndex        =   1
      Top             =   480
      Width           =   2175
   End
   Begin VB.CommandButton cmdEsc 
      Cancel          =   -1  'True
      Caption         =   "ESC"
      Height          =   450
      Left            =   7320
      TabIndex        =   4
      Top             =   6240
      Width           =   1200
   End
   Begin MSChartLib.MSChart chtStatistik 
      Height          =   4575
      Left            =   0
      OleObjectBlob   =   "StatBild.frx":0000
      TabIndex        =   2
      Top             =   1080
      Width           =   2535
   End
   Begin VB.Label lblStatistikWert 
      Caption         =   "&AEP"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   8
      Left            =   4800
      TabIndex        =   44
      Top             =   3480
      Width           =   975
   End
   Begin VB.Label lblStatistikWert 
      Caption         =   "&AEP"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   19
      Left            =   7440
      TabIndex        =   43
      Top             =   3720
      Width           =   615
   End
   Begin VB.Label lblStatistikWert 
      Caption         =   "&AEP"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   18
      Left            =   7440
      TabIndex        =   42
      Top             =   3240
      Width           =   735
   End
   Begin VB.Label lblStatistikWert 
      Caption         =   "&AEP"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   17
      Left            =   8040
      TabIndex        =   41
      Top             =   2880
      Width           =   615
   End
   Begin VB.Label lblStatistikWert 
      Caption         =   "&AEP"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   16
      Left            =   7440
      TabIndex        =   40
      Top             =   2880
      Width           =   615
   End
   Begin VB.Label lblStatistikWert 
      Caption         =   "&AEP"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   15
      Left            =   7680
      TabIndex        =   39
      Top             =   2400
      Width           =   735
   End
   Begin VB.Label lblStatistikWert 
      Caption         =   "&AEP"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   14
      Left            =   6840
      TabIndex        =   38
      Top             =   2400
      Width           =   615
   End
   Begin VB.Label lblStatistik 
      Caption         =   "Übl. Lieferant"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   19
      Left            =   5880
      TabIndex        =   37
      Top             =   3720
      Width           =   1560
   End
   Begin VB.Label lblStatistik 
      Caption         =   "optimal"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   18
      Left            =   6120
      TabIndex        =   36
      Top             =   3240
      Width           =   960
   End
   Begin VB.Label lblStatistik 
      Caption         =   "vorgeschrieben"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   17
      Left            =   5760
      TabIndex        =   35
      Top             =   2880
      Width           =   1680
   End
   Begin VB.Label lblStatistik 
      Caption         =   "allgemein"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   16
      Left            =   5640
      TabIndex        =   34
      Top             =   2520
      Width           =   1080
   End
   Begin VB.Label lblStatistik 
      Caption         =   "MM"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   15
      Left            =   7680
      TabIndex        =   33
      Top             =   1920
      Width           =   720
   End
   Begin VB.Label lblStatistik 
      Caption         =   "BM"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   14
      Left            =   6720
      TabIndex        =   32
      Top             =   1920
      Width           =   720
   End
   Begin VB.Label lblStatistikWert 
      Caption         =   "&AEP"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   13
      Left            =   4800
      TabIndex        =   31
      Top             =   6120
      Width           =   975
   End
   Begin VB.Label lblStatistikWert 
      Caption         =   "&AEP"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   12
      Left            =   4800
      TabIndex        =   30
      Top             =   5640
      Width           =   975
   End
   Begin VB.Label lblStatistikWert 
      Caption         =   "&AEP"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   11
      Left            =   4920
      TabIndex        =   29
      Top             =   5160
      Width           =   975
   End
   Begin VB.Label lblStatistikWert 
      Caption         =   "&AEP"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   10
      Left            =   5280
      TabIndex        =   28
      Top             =   4560
      Width           =   975
   End
   Begin VB.Label lblStatistikWert 
      Caption         =   "&AEP"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   9
      Left            =   5520
      TabIndex        =   27
      Top             =   3960
      Width           =   975
   End
   Begin VB.Label lblStatistik 
      Caption         =   "Lagerstand POS"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   13
      Left            =   2400
      TabIndex        =   26
      Top             =   6120
      Width           =   2160
   End
   Begin VB.Label lblStatistik 
      Caption         =   "Neueres Ablaufdatum"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   12
      Left            =   2520
      TabIndex        =   25
      Top             =   5760
      Width           =   2160
   End
   Begin VB.Label lblStatistik 
      Caption         =   "Älteres Ablaufdatum"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   11
      Left            =   2640
      TabIndex        =   24
      Top             =   5160
      Width           =   2160
   End
   Begin VB.Label lblStatistik 
      Caption         =   "Etikettentyp"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   10
      Left            =   2640
      TabIndex        =   23
      Top             =   4560
      Width           =   2295
   End
   Begin VB.Label lblStatistik 
      Caption         =   "Int. Streichung/2 abg."
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   9
      Left            =   2640
      TabIndex        =   22
      Top             =   3960
      Width           =   2655
   End
   Begin VB.Label lblStatistik 
      Caption         =   "Strichcode"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   8
      Left            =   2760
      TabIndex        =   21
      Top             =   3480
      Width           =   1335
   End
   Begin VB.Label lblStatistik 
      Caption         =   "AB"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   5
      Left            =   3000
      TabIndex        =   20
      Top             =   1800
      Width           =   1215
   End
   Begin VB.Label lblStatistikWert 
      Caption         =   "&AEP"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   7
      Left            =   4440
      TabIndex        =   19
      Top             =   2880
      Width           =   975
   End
   Begin VB.Label lblStatistikWert 
      Caption         =   "&AEP"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   6
      Left            =   4320
      TabIndex        =   18
      Top             =   2520
      Width           =   975
   End
   Begin VB.Label lblStatistikWert 
      Caption         =   "&AEP"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   5
      Left            =   7320
      TabIndex        =   17
      Top             =   1200
      Width           =   975
   End
   Begin VB.Label lblStatistikWert 
      Caption         =   "&AEP"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   4
      Left            =   5880
      TabIndex        =   16
      Top             =   1200
      Width           =   975
   End
   Begin VB.Label lblStatistikWert 
      Caption         =   "&AEP"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   3
      Left            =   4680
      TabIndex        =   15
      Top             =   1320
      Width           =   975
   End
   Begin VB.Label lblStatistikWert 
      Caption         =   "&AEP"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   2
      Left            =   7320
      TabIndex        =   14
      Top             =   840
      Width           =   975
   End
   Begin VB.Label lblStatistikWert 
      Caption         =   "&AEP"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   1
      Left            =   5880
      TabIndex        =   13
      Top             =   840
      Width           =   975
   End
   Begin VB.Label lblStatistikWert 
      Caption         =   "&AEP"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   0
      Left            =   4680
      TabIndex        =   12
      Top             =   840
      Width           =   975
   End
   Begin VB.Label lblStatistik 
      Caption         =   "Preiskalkulation"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   7
      Left            =   2640
      TabIndex        =   11
      Top             =   2760
      Width           =   1680
   End
   Begin VB.Label lblStatistik 
      Caption         =   "Zuzahlung"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   6
      Left            =   2640
      TabIndex        =   10
      Top             =   2400
      Width           =   1215
   End
   Begin VB.Label lblStatistik 
      Caption         =   "Apotheke"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   4
      Left            =   3120
      TabIndex        =   9
      Top             =   1320
      Width           =   1335
   End
   Begin VB.Label lblStatistik 
      Caption         =   "Taxe"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   3
      Left            =   3360
      TabIndex        =   8
      Top             =   840
      Width           =   1215
   End
   Begin VB.Label lblStatistik 
      Caption         =   "Festbetr."
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   2
      Left            =   7200
      TabIndex        =   7
      Top             =   240
      Width           =   1335
   End
   Begin VB.Label lblStatistik 
      Caption         =   "AVP"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   1
      Left            =   6120
      TabIndex        =   6
      Top             =   240
      Width           =   975
   End
   Begin VB.Label lblStatistik 
      Caption         =   "AEP"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   0
      Left            =   4920
      TabIndex        =   5
      Top             =   240
      Width           =   975
   End
   Begin VB.Label lblDiagrammTyp 
      Caption         =   "&Diagrammtyp"
      Height          =   255
      Left            =   120
      TabIndex        =   0
      Top             =   600
      Width           =   1575
   End
End
Attribute VB_Name = "frmStatBild"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim INI_DATEI As String

Dim DiagrammTyp%

Dim ArtStat1 As clsArtStatistik

Dim erg%

Private Const DefErrModul = "StatBild.FRM"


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
Dim i%, spBreite%, ind%, iAnzZeilen%, RowHe%, bis%, bis2%, he%
Dim TxtHe%, yDiff%, MaxWi%, wi%, MaxHe%, iAdd%, x%, iFontSize%
Dim sp&
Dim h$, h2$

INI_DATEI = CurDir + "\winop.ini"
   
Call wpara.InitFont(Me)

Width = wpara.WorkAreaWidth - (450 * wpara.BildFaktor)
Height = wpara.WorkAreaHeight - (450 * wpara.BildFaktor)
Top = (wpara.WorkAreaHeight - Height) / 2
Left = (wpara.WorkAreaWidth - Width) / 2

'h$ = "Statistik-Anzeige für PZN "
'h$ = h$ + frmArtStamm.lblHeaderWert(0) + "     "
'h$ = h$ + frmArtStamm.lblHeaderWert(1)
'Caption = h$

With lblDiagrammTyp
    .Left = wpara.LinksX
    .Top = wpara.TitelY
End With

With cboDiagrammTyp
    .Clear
    .AddItem "Balken 2D"
    .AddItem "Linie 2D"
    .AddItem "Fläche 2D"
    .AddItem "Schnitt 2D"
    .AddItem "Kombination 2D"
    .AddItem "Kreis 2D"
    .AddItem "X Y (Punkt) 2D"
    
    .AddItem "Säule 3D"
    .AddItem "Linie 3D"
    .AddItem "Fläche 3D"
    .AddItem "Schritt 3D"
    .AddItem "Kombination 3D"
'    .ListIndex = DiagrammTyp%
    
    .Left = lblDiagrammTyp.Left + lblDiagrammTyp.Width + 150
    .Top = lblDiagrammTyp.Top - yDiff%
    .Width = TextWidth(String(20, "X"))
End With

With chtStatistik
    .Width = ScaleWidth * 2 / 3
    .Left = lblDiagrammTyp.Left
    .Top = lblDiagrammTyp.Top + lblDiagrammTyp.Height + 300
End With

With flxInfoZusatz
    .Rows = 2
    .Width = chtStatistik.Width
    .Height = .RowHeight(0) * .Rows + 90
    .Left = chtStatistik.Left
    .Top = ScaleHeight - .Height - 300
    
    .Cols = 15
    sp& = .Width / 15
    For i% = 0 To 14
        .ColWidth(i%) = sp&
    Next i%
End With
        
With chtStatistik
    .Height = flxInfoZusatz.Top - .Top - 150
End With


Font.Name = wpara.FontName(1)
Font.Size = wpara.FontSize(1)


he% = cboDiagrammTyp.Height + 45
MaxHe% = ScaleHeight - wpara.ButtonY - wpara.TitelY - 300
MaxWi% = ScaleWidth - (chtStatistik.Left + chtStatistik.Width + 600)
For i% = wpara.FontSize(0) To 5 Step -1
    Me.FontSize = i%
    he% = cboDiagrammTyp.Height + 45
    If ((he * 17) < MaxHe%) Then
        If (TextWidth(String(35, "X")) < MaxWi%) Then
            Exit For
        End If
    End If
    
    cboDiagrammTyp.Font.Size = cboDiagrammTyp.Font.Size - 1
Next i%
iFontSize% = i%

Call StatBildBefuellen

For i% = 0 To 19
    With lblStatistik(i%)
        .FontSize = iFontSize%
        .Height = TextHeight("Äg") + 60
        .Width = TextWidth(.Caption) + 90
    End With
    With lblStatistikWert(i%)
'        If (i% < 7) Then
'            .Caption = frmArtStamm.txtStammdaten2(i%).text
'        ElseIf (i% >= 14) Then
'            .Caption = frmArtStamm.txtStammdaten3(i% - 7).text
'        ElseIf (i% >= 8) Then
'            .Caption = Trim(frmArtStamm.txtStammdaten3(i% - 8).text)
'        End If
        .FontSize = iFontSize%
        .Height = TextHeight("Äg") + 60
        .Width = TextWidth(.Caption) + 90
        .ForeColor = vbBlue
    End With
Next i%
With lblStatistikWert(7)
'    .Caption = frmArtStamm.cboStammdaten2(1).text
    .Width = TextWidth(.Caption) + 90
End With
With lblStatistikWert(10)
'    .Caption = frmArtStamm.cboStammdaten3(0).text
    .Width = TextWidth(.Caption) + 90
End With
With lblStatistikWert(13)
'    .Caption = frmArtStamm.txtStammdaten3(6).text
    .Width = TextWidth(.Caption) + 90
End With
With lblStatistikWert(19)
'    .Caption = frmArtStamm.cboStammdaten3(1).text
    .Width = TextWidth(.Caption) + 90
End With

TxtHe% = lblStatistik(0).Height
yDiff% = 0


'''''''''''''''''''''''''''''''''
MaxWi% = 0
x% = chtStatistik.Left + chtStatistik.Width + 150
For i% = 3 To 7
    lblStatistik(i%).Left = x% + 150
    wi% = lblStatistik(i%).Width
    If (wi% > MaxWi%) Then
        MaxWi% = wi%
    End If
Next i%
lblStatistik(0).Left = lblStatistik(3).Left + MaxWi% + 105
lblStatistik(1).Left = lblStatistik(0).Left + TextWidth(String(7, "9")) + 105
lblStatistik(2).Left = lblStatistik(1).Left + TextWidth(String(7, "9")) + 105

For i% = 0 To 2
    lblStatistikWert(i%).Left = lblStatistik(i%).Left
    lblStatistikWert(i% + 3).Left = lblStatistik(i%).Left
Next i%
For i% = 6 To 7
    lblStatistikWert(i%).Left = lblStatistikWert(0).Left
Next i%

MaxWi% = 0
For i% = 8 To 19
    lblStatistik(i%).Left = x% + 150
    wi% = lblStatistik(i%).Width
    If (wi% > MaxWi%) Then
        MaxWi% = wi%
    End If
Next i%
lblStatistik(14).Left = lblStatistik(0).Left
lblStatistik(15).Left = lblStatistik(1).Left

lblStatistikWert(8).Left = lblStatistik(8).Left + MaxWi% + 105
For i% = 9 To 13
    lblStatistikWert(i%).Left = lblStatistikWert(8).Left
Next i%
For i% = 14 To 15
    lblStatistikWert(i%).Left = lblStatistik(i%).Left
    lblStatistikWert(i% + 2).Left = lblStatistik(i%).Left
Next i%
For i% = 18 To 19
    lblStatistikWert(i%).Left = lblStatistikWert(14).Left
Next i%

lblStatistik(0).Top = wpara.TitelY
For i% = 1 To 19
    If (i% < 3) Then
        iAdd% = -TxtHe%
    ElseIf (i% = 3) Then
        iAdd% = 0
    ElseIf (i% = 5) Then
        iAdd% = -TxtHe%
'    ElseIf (i% = 6) Then
'        iAdd% = -TxtHe% / 2
    ElseIf (i% = 8) Or (i% = 14) Then
        iAdd% = TxtHe% ' / 2
    ElseIf (i% = 15) Then
        iAdd% = -TxtHe%
    ElseIf (i% = 16) Then
        iAdd% = 0
    Else
        iAdd% = 30
    End If
    lblStatistik(i%).Top = lblStatistik(i% - 1).Top + TxtHe% + iAdd%
Next i%

For i% = 0 To 2
    lblStatistikWert(i%).Top = lblStatistik(3).Top - yDiff%
    lblStatistikWert(i% + 3).Top = lblStatistik(4).Top - yDiff%
Next i%
For i% = 6 To 19
    lblStatistikWert(i%).Top = lblStatistik(i%).Top - yDiff%
Next i%
For i% = 14 To 15
    lblStatistikWert(i%).Top = lblStatistik(16).Top - yDiff%
    lblStatistikWert(i% + 2).Top = lblStatistik(17).Top - yDiff%
Next i%

For i% = 1 To 6
    lblStatistikWert(i%).Width = lblStatistikWert(0).Width
Next i%
lblStatistik(5).Visible = False
For i% = 14 To 17
    lblStatistikWert(i%).Width = lblStatistikWert(0).Width
Next i%



With cmdEsc
    .Width = wpara.ButtonX%
    .Height = wpara.ButtonY%
    .Top = ScaleHeight - .Height - 300
    .Left = ScaleWidth - .Width - 300
End With

'txtLagerBew(0).text = StammdatenPzn$

Set ArtStat1 = New clsArtStatistik
erg% = ArtStat1.StatistikRechnen(StammdatenPzn$)

Call ZeigeDiagramm
Call ZeigeInfoZusatz

Set ArtStat1 = Nothing
        
Call DefErrPop
End Sub

Sub ZeigeDiagramm()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("ZeigeDiagramm")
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
Dim i%, j%, r%, g%, b%, row%, col%, Monat%
Dim AltJahr&, Jahr&, Termin&
Dim iWert!
Dim h$

With chtStatistik
    .chartType = VtChChartType3dBar

    With .Legend.Location
        .Visible = True
        .LocationType = VtChLocationTypeLeft
    End With
        
    With .DataGrid
        .ColumnCount = 3
        
        For i% = 1 To .ColumnCount
            .ColumnLabel(i%, 1) = Format(Year(Now) - i% + 1, "0000")
        Next i%
        
        .RowCount = 12
        Termin& = ArtStat1.Anfang - 1
        Jahr& = (Termin& - 1) \ 12
        row% = Termin& - Jahr& * 12 + 1
        For i% = 1 To .RowCount
            .RowLabel(i%, 1) = para.MonatKurz(i%)
        Next i%
        
        r% = 270
        For i% = 1 To chtStatistik.Plot.SeriesCollection.Count
            With chtStatistik.Plot.SeriesCollection(i%).DataPoints(-1)
                b% = 0
                g% = 0
                r% = 0
                If (i% = 1) Then
                    r% = 250
                ElseIf (i% = 2) Then
                    g% = 250
                Else
                    b% = 250
                End If
                .Brush.FillColor.Set r%, g%, b%
            End With
        Next
        
        
        For i% = 1 To .ColumnCount
            For j% = 1 To .RowCount
                .SetData j%, i%, 0, False
            Next j%
        Next i%
        
        If (erg%) Then
            AltJahr& = Year(Now) - 2
            j% = 0
'            row% = 1
            For i% = 23 To 1 Step -1
                Termin& = ArtStat1.Anfang - i% - 1
                Jahr& = (Termin& - 1) \ 12
                Monat% = Termin& - Jahr& * 12
                If (AltJahr& <> Jahr&) Then
                    row% = 1
                    AltJahr& = Jahr&
                End If
                
'                .RowLabel(i%, 1) = Para1.MonatKurz(Monat%)
                
                iWert! = ArtStat1.MonatsWert(i% + 1)
                If (iWert! = 0) Then
                    h$ = ""
                Else
                    h$ = Str$(iWert!)
                End If
                .SetData row%, Year(Now) - Jahr& + 1, iWert!, False
                row% = row% + 1
                j% = j% + 1
            Next i%
'        Else
'            For i% = 0 To .Cols - 1
'                .TextMatrix(0, i%) = ""
'                .TextMatrix(1, i%) = ""
'            Next i%
        End If
        
        Call cboDiagrammTyp_Click
    End With
End With

Call DefErrPop
End Sub

Private Sub cboDiagrammTyp_Click()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("cboDiagrammTyp_Click")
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
Dim i%, ind%
Dim l&
Dim h$
Dim typ

DiagrammTyp% = cboDiagrammTyp.ListIndex
Select Case DiagrammTyp%
    Case 0
        typ = VtChChartType2dBar
    Case 1
        typ = VtChChartType2dLine
    Case 2
        typ = VtChChartType2dArea
    Case 3
        typ = VtChChartType2dStep
    Case 4
        typ = VtChChartType2dCombination
    Case 5
        typ = VtChChartType2dPie
    Case 6
        typ = VtChChartType2dXY
    Case 7
        typ = VtChChartType3dBar
    Case 8
        typ = VtChChartType3dLine
    Case 9
        typ = VtChChartType3dArea
    Case 10
        typ = VtChChartType3dStep
    Case 11
        typ = VtChChartType3dCombination
End Select

chtStatistik.chartType = typ

If (Me.Visible) Then
    h$ = Format(DiagrammTyp%, "0")
    l& = WritePrivateProfileString("ArtikelStamm", "DiagrammTyp", h$, INI_DATEI)
End If

Call DefErrPop
End Sub

Sub ZeigeInfoZusatz()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("ZeigeInfoZusatz")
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
Dim i%, j%, Monat%, row%, col%
Dim Jahr&, AltJahr&, Termin&
Dim iWert!

With flxInfoZusatz
    .Redraw = False
    .GridLines = flexGridInset
    .SelectionMode = flexSelectionFree
    .Rows = 2
    .FixedRows = 1
    .Cols = 15
  
    .FillStyle = flexFillRepeat
    .col = 0
    .row = 1
    .ColSel = .Cols - 1
    .RowSel = .Rows - 1
    .CellBackColor = vbWhite
    
    .col = 0
    .row = 0
    .ColSel = .Cols - 1
    .RowSel = .Rows - 1
    .CellAlignment = flexAlignCenterCenter
    .FillStyle = flexFillSingle

    If (erg%) Then
        AltJahr& = -1
        j% = 0
        For i% = 0 To 12
            Termin& = ArtStat1.Anfang - i% - 1
            Jahr& = (Termin& - 1) \ 12
            Monat% = Termin& - Jahr& * 12
            If (AltJahr& <> Jahr&) Then
                .TextMatrix(0, j%) = Str$(Jahr&)
                iWert! = ArtStat1.JahresWert(Jahr&)
                If (iWert! <> 0!) Then
                    .TextMatrix(1, j%) = Str$(iWert!)
                Else
                    .TextMatrix(1, j%) = ""
                End If
                .row = 0
                .col = j%
                .CellFontBold = True
                .CellFontSize = .Font.Size
                .row = 1
                .CellBackColor = .BackColorFixed
                .CellFontBold = True
                .CellFontSize = .Font.Size
                j% = j% + 1
                AltJahr& = Jahr&
            End If
            
            .TextMatrix(0, j%) = para.MonatKurz(Monat%)
            
            iWert! = ArtStat1.MonatsWert(i% + 1)
            If (iWert! = 0) Then
                .TextMatrix(1, j%) = ""
            Else
                .TextMatrix(1, j%) = Str$(iWert!)
            End If
            j% = j% + 1
        Next i%
    Else
        For i% = 0 To .Cols - 1
            .TextMatrix(0, i%) = ""
            .TextMatrix(1, i%) = ""
        Next i%
    End If
    
    .Redraw = True
End With

Call DefErrPop
End Sub

Sub HoleIniWerte()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("HoleIniWerte")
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
Dim l&
Dim h$

h$ = Space$(100)
l& = GetPrivateProfileString("ArtikelStamm", "DiagrammTyp", h$, h$, 101, INI_DATEI)
h$ = Trim$(Left$(h$, l&))

DiagrammTyp% = Val(h$)

Call DefErrPop
End Sub

Sub StatBildBefuellen()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("StatBildBefuellen")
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
Dim h$

h$ = "Statistik-Anzeige für PZN "
h$ = h$ + frmArtStamm.lblHeaderWert(0) + "     "
h$ = h$ + frmArtStamm.lblHeaderWert(1)
Me.Caption = h$

With cboDiagrammTyp
    .ListIndex = DiagrammTyp%
End With

For i% = 0 To 19
    With lblStatistikWert(i%)
        If (i% < 7) Then
            .Caption = frmArtStamm.txtStammdaten2(i%).text
        ElseIf (i% >= 14) Then
            .Caption = frmArtStamm.txtStammdaten3(i% - 7).text
        ElseIf (i% >= 8) Then
            .Caption = Trim(frmArtStamm.txtStammdaten3(i% - 8).text)
        End If
    End With
Next i%
With lblStatistikWert(7)
    .Caption = frmArtStamm.cboStammdaten2(1).text
End With
With lblStatistikWert(10)
    .Caption = frmArtStamm.cboStammdaten3(0).text
End With
With lblStatistikWert(13)
    .Caption = frmArtStamm.txtStammdaten3(6).text
End With
With lblStatistikWert(19)
    .Caption = frmArtStamm.cboStammdaten3(1).text
End With

Call DefErrPop
End Sub



