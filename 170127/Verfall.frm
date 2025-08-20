VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{6B7E6392-850A-101B-AFC0-4210102A8DA7}#1.3#0"; "COMCTL32.OCX"
Object = "{FE0065C0-1B7B-11CF-9D53-00AA003C9CB6}#1.1#0"; "COMCT232.OCX"
Begin VB.Form frmVerfall 
   ClientHeight    =   8940
   ClientLeft      =   60
   ClientTop       =   720
   ClientWidth     =   12810
   BeginProperty Font 
      Name            =   "Arial"
      Size            =   9.75
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "Verfall.frx":0000
   KeyPreview      =   -1  'True
   LinkMode        =   1  'Quelle
   LinkTopic       =   "Fernsteuerung"
   ScaleHeight     =   8940
   ScaleWidth      =   12810
   Begin VB.ListBox lstSortierung 
      Height          =   300
      Left            =   7800
      Sorted          =   -1  'True
      TabIndex        =   20
      Top             =   240
      Visible         =   0   'False
      Width           =   855
   End
   Begin VB.PictureBox picTemp 
      Height          =   375
      Left            =   11400
      ScaleHeight     =   315
      ScaleWidth      =   915
      TabIndex        =   19
      TabStop         =   0   'False
      Top             =   2400
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.PictureBox picToolbarOrg 
      AutoRedraw      =   -1  'True
      BorderStyle     =   0  'Kein
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   11280
      ScaleHeight     =   360
      ScaleWidth      =   1095
      TabIndex        =   18
      TabStop         =   0   'False
      Top             =   120
      Visible         =   0   'False
      Width           =   1095
   End
   Begin VB.PictureBox picAnimationBack 
      Appearance      =   0  '2D
      BackColor       =   &H80000018&
      ForeColor       =   &H80000008&
      Height          =   2400
      Left            =   2400
      ScaleHeight     =   2370
      ScaleWidth      =   5625
      TabIndex        =   13
      Top             =   2160
      Visible         =   0   'False
      Width           =   5655
      Begin ComCtl2.Animation aniAnimation 
         Height          =   1095
         Left            =   2280
         TabIndex        =   14
         Top             =   720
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
         Left            =   240
         TabIndex        =   15
         Top             =   180
         Width           =   5355
      End
   End
   Begin VB.PictureBox picSave 
      Height          =   615
      Left            =   4080
      ScaleHeight     =   555
      ScaleWidth      =   435
      TabIndex        =   10
      TabStop         =   0   'False
      Top             =   360
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.PictureBox picToolbar 
      BorderStyle     =   0  'Kein
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   3240
      ScaleHeight     =   360
      ScaleWidth      =   1335
      TabIndex        =   1
      TabStop         =   0   'False
      Top             =   0
      Visible         =   0   'False
      Width           =   1335
      Begin VB.CommandButton cmdToolbar 
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Index           =   0
         Left            =   120
         Style           =   1  'Grafisch
         TabIndex        =   2
         TabStop         =   0   'False
         Top             =   120
         Width           =   495
      End
   End
   Begin VB.PictureBox picToolTip 
      Appearance      =   0  '2D
      BackColor       =   &H80000018&
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   495
      Left            =   1920
      ScaleHeight     =   465
      ScaleWidth      =   825
      TabIndex        =   3
      Top             =   0
      Visible         =   0   'False
      Width           =   855
   End
   Begin VB.PictureBox picBack 
      AutoRedraw      =   -1  'True
      BorderStyle     =   0  'Kein
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   8640
      Index           =   0
      Left            =   0
      ScaleHeight     =   8640
      ScaleWidth      =   10695
      TabIndex        =   0
      TabStop         =   0   'False
      Top             =   840
      Visible         =   0   'False
      Width           =   10695
      Begin VB.PictureBox picBestellWerte 
         AutoRedraw      =   -1  'True
         Height          =   615
         Left            =   960
         ScaleHeight     =   555
         ScaleWidth      =   1035
         TabIndex        =   12
         TabStop         =   0   'False
         Top             =   2040
         Visible         =   0   'False
         Width           =   1095
      End
      Begin VB.CommandButton cmdEsc 
         Cancel          =   -1  'True
         Caption         =   "ESC"
         Height          =   450
         Index           =   0
         Left            =   5280
         TabIndex        =   8
         TabStop         =   0   'False
         Top             =   5520
         Width           =   1200
      End
      Begin VB.CommandButton cmdOk 
         Caption         =   "OK"
         Default         =   -1  'True
         Height          =   450
         Index           =   0
         Left            =   3600
         TabIndex        =   9
         TabStop         =   0   'False
         Top             =   5400
         Width           =   1200
      End
      Begin MSFlexGridLib.MSFlexGrid flxarbeit 
         Height          =   3960
         Index           =   0
         Left            =   240
         TabIndex        =   4
         Top             =   720
         Width           =   9480
         _ExtentX        =   16722
         _ExtentY        =   6985
         _Version        =   393216
         Rows            =   0
         Cols            =   0
         FixedRows       =   0
         FixedCols       =   0
         BackColor       =   -2147483633
         BackColorBkg    =   16514774
         ScrollTrack     =   -1  'True
         FocusRect       =   0
         GridLines       =   0
         ScrollBars      =   2
      End
      Begin MSFlexGridLib.MSFlexGrid flxInfo 
         Height          =   1500
         Index           =   0
         Left            =   600
         TabIndex        =   6
         Top             =   840
         Width           =   9480
         _ExtentX        =   16722
         _ExtentY        =   2646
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
      Begin MSFlexGridLib.MSFlexGrid flxInfoZusatz 
         Height          =   780
         Index           =   0
         Left            =   480
         TabIndex        =   11
         TabStop         =   0   'False
         Top             =   5040
         Width           =   3000
         _ExtentX        =   5292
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
      Begin MSFlexGridLib.MSFlexGrid flxSummen 
         Height          =   540
         Left            =   0
         TabIndex        =   17
         TabStop         =   0   'False
         Top             =   0
         Width           =   1920
         _ExtentX        =   3387
         _ExtentY        =   953
         _Version        =   393216
         Rows            =   0
         Cols            =   1
         FixedRows       =   0
         FixedCols       =   0
         BackColor       =   -2147483633
         BackColorBkg    =   -2147483633
         Enabled         =   0   'False
         FocusRect       =   0
         HighLight       =   2
         GridLines       =   0
         GridLinesFixed  =   1
         ScrollBars      =   2
         SelectionMode   =   1
      End
      Begin VB.Label lblArbeit 
         Alignment       =   2  'Zentriert
         BackColor       =   &H00C0C0FF&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Index           =   0
         Left            =   90
         TabIndex        =   5
         Top             =   195
         Width           =   9615
      End
      Begin VB.Label lblInfo 
         Alignment       =   2  'Zentriert
         BackColor       =   &H00C0C0FF&
         Caption         =   "Information zu Artikel"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Index           =   0
         Left            =   90
         TabIndex        =   7
         Top             =   270
         Width           =   9615
      End
   End
   Begin MSFlexGridLib.MSFlexGrid flxHidden 
      Height          =   480
      Left            =   6120
      TabIndex        =   16
      Top             =   0
      Visible         =   0   'False
      Width           =   1215
      _ExtentX        =   2143
      _ExtentY        =   847
      _Version        =   393216
      Rows            =   0
      Cols            =   0
      FixedRows       =   0
      FixedCols       =   0
      BackColor       =   -2147483633
      BackColorBkg    =   -2147483633
      ScrollTrack     =   -1  'True
      FocusRect       =   0
      HighLight       =   2
      ScrollBars      =   2
      SelectionMode   =   1
   End
   Begin ComctlLib.ImageList imgToolbar 
      Index           =   3
      Left            =   11880
      Top             =   1200
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      MaskColor       =   12632256
      _Version        =   327682
   End
   Begin ComctlLib.ImageList imgToolbar 
      Index           =   4
      Left            =   11880
      Top             =   1800
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      MaskColor       =   12632256
      _Version        =   327682
   End
   Begin ComctlLib.ImageList imgToolbar 
      Index           =   2
      Left            =   11880
      Top             =   600
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      MaskColor       =   12632256
      _Version        =   327682
   End
   Begin ComctlLib.ImageList imgToolbar 
      Index           =   1
      Left            =   0
      Top             =   0
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   32
      ImageHeight     =   32
      MaskColor       =   12632256
      _Version        =   327682
      BeginProperty Images {0713E8C2-850A-101B-AFC0-4210102A8DA7} 
         NumListImages   =   25
         BeginProperty ListImage1 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "Verfall.frx":0442
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "Verfall.frx":06D4
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "Verfall.frx":09EE
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "Verfall.frx":0C80
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "Verfall.frx":0D92
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "Verfall.frx":1024
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "Verfall.frx":133E
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "Verfall.frx":1658
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "Verfall.frx":1972
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "Verfall.frx":1C04
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "Verfall.frx":1E96
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "Verfall.frx":2128
            Key             =   ""
         EndProperty
         BeginProperty ListImage13 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "Verfall.frx":2442
            Key             =   ""
         EndProperty
         BeginProperty ListImage14 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "Verfall.frx":26D4
            Key             =   ""
         EndProperty
         BeginProperty ListImage15 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "Verfall.frx":29EE
            Key             =   ""
         EndProperty
         BeginProperty ListImage16 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "Verfall.frx":2D08
            Key             =   ""
         EndProperty
         BeginProperty ListImage17 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "Verfall.frx":3022
            Key             =   ""
         EndProperty
         BeginProperty ListImage18 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "Verfall.frx":333C
            Key             =   ""
         EndProperty
         BeginProperty ListImage19 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "Verfall.frx":35CE
            Key             =   ""
         EndProperty
         BeginProperty ListImage20 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "Verfall.frx":3860
            Key             =   ""
         EndProperty
         BeginProperty ListImage21 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "Verfall.frx":3AF2
            Key             =   ""
         EndProperty
         BeginProperty ListImage22 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "Verfall.frx":3E0C
            Key             =   ""
         EndProperty
         BeginProperty ListImage23 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "Verfall.frx":4126
            Key             =   ""
         EndProperty
         BeginProperty ListImage24 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "Verfall.frx":4440
            Key             =   ""
         EndProperty
         BeginProperty ListImage25 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "Verfall.frx":475A
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin ComctlLib.ImageList imgToolbar 
      Index           =   0
      Left            =   0
      Top             =   0
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   16
      ImageHeight     =   16
      MaskColor       =   12632256
      _Version        =   327682
      BeginProperty Images {0713E8C2-850A-101B-AFC0-4210102A8DA7} 
         NumListImages   =   25
         BeginProperty ListImage1 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "Verfall.frx":4A74
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "Verfall.frx":4B86
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "Verfall.frx":4E18
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "Verfall.frx":50AA
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "Verfall.frx":51BC
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "Verfall.frx":544E
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "Verfall.frx":56E0
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "Verfall.frx":59FA
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "Verfall.frx":5D14
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "Verfall.frx":5FA6
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "Verfall.frx":6238
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "Verfall.frx":64CA
            Key             =   ""
         EndProperty
         BeginProperty ListImage13 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "Verfall.frx":67E4
            Key             =   ""
         EndProperty
         BeginProperty ListImage14 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "Verfall.frx":6A76
            Key             =   ""
         EndProperty
         BeginProperty ListImage15 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "Verfall.frx":6D90
            Key             =   ""
         EndProperty
         BeginProperty ListImage16 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "Verfall.frx":70AA
            Key             =   ""
         EndProperty
         BeginProperty ListImage17 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "Verfall.frx":73C4
            Key             =   ""
         EndProperty
         BeginProperty ListImage18 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "Verfall.frx":76DE
            Key             =   ""
         EndProperty
         BeginProperty ListImage19 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "Verfall.frx":77F0
            Key             =   ""
         EndProperty
         BeginProperty ListImage20 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "Verfall.frx":7902
            Key             =   ""
         EndProperty
         BeginProperty ListImage21 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "Verfall.frx":7A14
            Key             =   ""
         EndProperty
         BeginProperty ListImage22 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "Verfall.frx":7D2E
            Key             =   ""
         EndProperty
         BeginProperty ListImage23 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "Verfall.frx":8048
            Key             =   ""
         EndProperty
         BeginProperty ListImage24 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "Verfall.frx":8362
            Key             =   ""
         EndProperty
         BeginProperty ListImage25 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "Verfall.frx":867C
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin VB.Menu mnuDatei 
      Caption         =   "&Datei"
      Begin VB.Menu mnuBeenden 
         Caption         =   "&Beenden"
      End
   End
   Begin VB.Menu mnuBearbeiten 
      Caption         =   "&Bearbeiten"
      Begin VB.Menu mnuBearbeitenInd 
         Caption         =   "Neue Liste"
         Index           =   0
         Shortcut        =   {F2}
      End
      Begin VB.Menu mnuBearbeitenInd 
         Caption         =   "Anzeige&Typ"
         Index           =   1
         Shortcut        =   {F3}
      End
      Begin VB.Menu mnuBearbeitenInd 
         Caption         =   ""
         Enabled         =   0   'False
         Index           =   2
         Shortcut        =   {F4}
      End
      Begin VB.Menu mnuBearbeitenInd 
         Caption         =   "&Entfernen"
         Index           =   3
         Shortcut        =   {F5}
      End
      Begin VB.Menu mnuBearbeitenInd 
         Caption         =   "&Drucken"
         Index           =   4
         Shortcut        =   {F6}
      End
      Begin VB.Menu mnuBearbeitenInd 
         Caption         =   "&Aktualisieren"
         Index           =   5
         Shortcut        =   {F7}
      End
      Begin VB.Menu mnuBearbeitenInd 
         Caption         =   "&Zusatzinfo"
         Index           =   6
         Shortcut        =   {F8}
      End
      Begin VB.Menu mnuBearbeitenInd 
         Caption         =   ""
         Enabled         =   0   'False
         Index           =   7
         Shortcut        =   {F9}
      End
      Begin VB.Menu mnuBearbeitenInd 
         Caption         =   "-"
         Index           =   8
      End
      Begin VB.Menu mnuBearbeitenInd 
         Caption         =   "Artike&l-Status"
         Index           =   9
         Shortcut        =   +{F2}
      End
      Begin VB.Menu mnuBearbeitenInd 
         Caption         =   "&Sortierung"
         Index           =   10
         Shortcut        =   +{F3}
      End
      Begin VB.Menu mnuBearbeitenInd 
         Caption         =   "Ablaufdatum 2"
         Index           =   11
         Shortcut        =   +{F4}
      End
      Begin VB.Menu mnuBearbeitenInd 
         Caption         =   "S&tatistik"
         Index           =   12
         Shortcut        =   +{F5}
      End
      Begin VB.Menu mnuBearbeitenInd 
         Caption         =   "Automatenware auslagern"
         Index           =   13
         Shortcut        =   +{F6}
      End
      Begin VB.Menu mnuBearbeitenInd 
         Caption         =   "Verfalldaten-&Vorschau"
         Index           =   14
         Shortcut        =   +{F7}
      End
      Begin VB.Menu mnuBearbeitenInd 
         Caption         =   "Kein Ablauf"
         Index           =   15
         Shortcut        =   +{F8}
      End
      Begin VB.Menu mnuBearbeitenInd 
         Caption         =   ""
         Enabled         =   0   'False
         Index           =   16
         Shortcut        =   +{F9}
      End
      Begin VB.Menu mnuDummy11 
         Caption         =   "-"
      End
      Begin VB.Menu mnuBearbeitenLayout 
         Caption         =   "La&yout editieren"
      End
      Begin VB.Menu mnuDummy12 
         Caption         =   "-"
      End
      Begin VB.Menu mnuPosPartner 
         Caption         =   "Lagerstand Partner-Apos"
         Shortcut        =   ^L
      End
      Begin VB.Menu mnuDummy13 
         Caption         =   "-"
      End
      Begin VB.Menu mnuBearbeitenZusatz 
         Caption         =   ""
         Index           =   0
      End
   End
   Begin VB.Menu mnuAnsicht 
      Caption         =   "&Ansicht"
      Begin VB.Menu mnuToolbar 
         Caption         =   "&Symbolleiste"
         Begin VB.Menu mnuToolbarVisible 
            Caption         =   "&Ausblenden"
         End
         Begin VB.Menu mnuToolbarPosition 
            Caption         =   "&Position"
            Begin VB.Menu mnuToolbarPositionInd 
               Caption         =   "&Oben"
               Checked         =   -1  'True
               Index           =   0
            End
            Begin VB.Menu mnuToolbarPositionInd 
               Caption         =   "&Rechts"
               Index           =   1
            End
            Begin VB.Menu mnuToolbarPositionInd 
               Caption         =   "&Unten"
               Index           =   2
            End
            Begin VB.Menu mnuToolbarPositionInd 
               Caption         =   "&Links"
               Index           =   3
            End
         End
         Begin VB.Menu mnuToolbarGross 
            Caption         =   "&Grosse Symbole"
         End
         Begin VB.Menu mnuToolbarLabels 
            Caption         =   "&Unterschriften"
            Checked         =   -1  'True
         End
      End
      Begin VB.Menu mnuNlToolbar 
         Caption         =   "&Symbolleiste"
         Visible         =   0   'False
         Begin VB.Menu mnuNlToolbarInd 
            Caption         =   "&kleine Symbole"
            Index           =   0
         End
         Begin VB.Menu mnuNlToolbarInd 
            Caption         =   "&mittlere Symbole"
            Index           =   1
         End
         Begin VB.Menu mnuNlToolbarInd 
            Caption         =   "&grosse Symbole"
            Index           =   2
         End
      End
      Begin VB.Menu mnuDummy8 
         Caption         =   "-"
      End
      Begin VB.Menu mnuZusatzInfo 
         Caption         =   "Artikel-S&tatistik"
      End
   End
End
Attribute VB_Name = "frmVerfall"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Const INI_SECTION = "Kontrollen"
Const INFO_SECTION = "Infobereich Kontrollen"

Dim WithEvents opToolbar As clsToolbar
Attribute opToolbar.VB_VarHelpID = -1
Dim opBereich As clsOpBereiche
Dim InfoMain As clsInfoBereich

'Dim InRowColChange%
Dim HochfahrenAktiv%
Dim ProgrammModus%
    
Dim ArtikelStatistik%

Dim KontrollenSort%
Dim KontrollenSortStr$(2)
Dim KontrollenTypStr$(4)

Dim HALTBAR%
Dim VerfallRec As VerfallArtStruct
Dim VerfallFixStr As String * 91
Dim VerfallDatei$

Dim MENGLIST%
Dim ListArtRec As ListArtStruct

Dim DruckAusDatei%

Private Const DefErrModul = "VERFALL.FRM"

Public Sub WechselModus(NeuerModus%, Optional NeuMachen% = True)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("WechselModus")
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
Dim h$
Static EnabledArray%(20)

KeinRowColChange% = True
Call opBereich.WechselModus(NeuerModus)
KeinRowColChange% = False
Call opToolbar.ShowToolbar
ProgrammModus% = NeuerModus%

'Select Case NeuerModus%
'    Case 0
'        mnuDatei.Enabled = True
'        mnuBearbeiten.Enabled = True
'        mnuAnsicht.Enabled = True
'
'        On Error Resume Next
'        For i% = MENU_F2 To MENU_SF9
'            mnuBearbeitenInd(i%).Enabled = EnabledArray%(i%)
'        Next i%
'        On Error GoTo DefErr
'
'        mnuBearbeitenLayout.Checked = False
'
'        cmdOk(0).Default = True
'        cmdEsc(0).Cancel = True
'
'        If (para.Newline) Then
'            flxarbeit(0).BackColorSel = RGB(135, 61, 52)
'            flxInfo(0).BackColorSel = RGB(135, 61, 52)
'        Else
'            flxarbeit(0).BackColorSel = vbHighlight
'            flxInfo(0).BackColorSel = vbHighlight
'        End If
'
'        h$ = Me.Caption
'        ind% = InStr(h$, " (EDITIER-MODUS)")
'        If (ind% > 0) Then h$ = Left$(h$, ind% - 1)
'        Me.Caption = h$
'    Case 1
'        mnuDatei.Enabled = False
'        mnuBearbeiten.Enabled = True
'        mnuAnsicht.Enabled = False
'
'        For i% = MENU_F2 To MENU_SF9
'            EnabledArray%(i%) = mnuBearbeitenInd(i%).Enabled
'        Next i%
'
'        mnuBearbeitenInd(MENU_F2).Enabled = True
'        mnuBearbeitenInd(MENU_F3).Enabled = False
'        mnuBearbeitenInd(MENU_F4).Enabled = False
'        mnuBearbeitenInd(MENU_F5).Enabled = True
'        mnuBearbeitenInd(MENU_F6).Enabled = False
'        mnuBearbeitenInd(MENU_F7).Enabled = False
'        mnuBearbeitenInd(MENU_F8).Enabled = True
'        mnuBearbeitenInd(MENU_F9).Enabled = False
'        mnuBearbeitenInd(MENU_SF2).Enabled = False
'        mnuBearbeitenInd(MENU_SF3).Enabled = False
'        mnuBearbeitenInd(MENU_SF4).Enabled = False
'        mnuBearbeitenInd(MENU_SF5).Enabled = False
'        mnuBearbeitenInd(MENU_SF6).Enabled = False
'        mnuBearbeitenInd(MENU_SF7).Enabled = False
'        mnuBearbeitenInd(MENU_SF8).Enabled = False
'
'        mnuBearbeitenLayout.Checked = True
'
'        cmdOk(0).Default = True
'        cmdEsc(0).Cancel = True
'
'        flxarbeit(0).BackColorSel = vbMagenta
'        flxInfo(0).BackColorSel = vbMagenta
'
'        h$ = Me.Caption
'        Me.Caption = h$ + " (EDITIER-MODUS)"
'End Select
'
'For i% = 0 To 7
'    cmdToolbar(i% + 1).Enabled = mnuBearbeitenInd(i%).Enabled
'Next i%
'For i% = 8 To 15
'    cmdToolbar(i% + 1).Enabled = mnuBearbeitenInd(i% + 1).Enabled
'Next i%
'Call opToolbar.ShowToolbar
'
''Me.Caption = ProgrammName$ + lblArbeit(NeuerModus%).Caption
'
'ProgrammModus% = NeuerModus%

Call DefErrPop
End Sub

Private Sub cmdEsc_Click(index As Integer)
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

Private Sub cmdToolbar_Click(index As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("cmdToolbar_Click")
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
If (index = 0) Then
'    Me.WindowState = vbMinimized
ElseIf (index <= 8) Then
    Call mnuBearbeitenInd_Click(index - 1)
ElseIf (index <= 16) Then
    Call mnuBearbeitenInd_Click(index)
ElseIf (index = 19) Then
    Call mnuBeenden_Click
End If

Call DefErrPop
End Sub

Private Sub flxarbeit_DragDrop(index As Integer, Source As Control, X As Single, y As Single)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("flxarbeit_DragDrop")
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
Call opToolbar.Move(flxarbeit(index), picBack(index), Source, X, y)
Call DefErrPop
End Sub

Private Sub flxarbeit_DblClick(index As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("flxArbeit_DblClick")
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
cmdOk(index).Value = True
Call DefErrPop
End Sub

Private Sub flxarbeit_LostFocus(index As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("flxArbeit_LostFocus")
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
Call DefErrPop
End Sub

Private Sub flxInfo_DblClick(index As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("flxInfo_DblClick")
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
If (index = 0) Then
    cmdOk(0).Value = True
End If

Call DefErrPop
End Sub

Private Sub flxInfo_DragDrop(index As Integer, Source As Control, X As Single, y As Single)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("flxInfo_DragDrop")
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
Call opToolbar.Move(flxInfo(index), picBack(index), Source, X, y)
Call DefErrPop
End Sub

Private Sub flxInfo_GotFocus(index As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("flxInfo_GotFocus")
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
Dim i%, ArbeitRow%, InfoRow%, aRow%, aCol%
Dim h$

If (index = 0) Then
    ArbeitRow% = flxarbeit(0).row
    
    With flxInfo(0)
        aRow% = .row
        aCol% = .col
        InfoRow% = 0
        
'        Call ActProgram.flxInfoGotFocus(InfoRow%)
        
        For i% = InfoRow% To (.Rows - 1)
            .TextMatrix(i%, 0) = ""
        Next i%
        For i% = 0 To (.Rows - 1)
            .row = i%
            .col = 0
            .CellFontBold = True
            .CellForeColor = .ForeColor
        Next i%
        
        .row = aRow%
        .col = aCol%
    End With
End If
Call DefErrPop
End Sub

Private Sub flxarbeit_GotFocus(index As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("flxArbeit_GotFocus")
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

If (KeinRowColChange% = False) Then
    Call ZeigeInfo
End If

Call DefErrPop
End Sub

Private Sub flxarbeit_RowColChange(index As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("flxarbeit_RowColChange")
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
Dim h$

If (picToolTip.Visible = True) Then
    picToolTip.Visible = False
End If

If (index = 0) Then
    If ((flxarbeit(0).Redraw = True) And (KeinRowColChange% = False)) Then
        Call HighlightZeile
        flxInfo(0).row = 0
        flxInfo(0).col = 0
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
Dim i%, j%, ind%
Dim l&
Dim h$

HochfahrenAktiv% = True

If (para.Newline) Then
    WindowState = frmAction.WindowState
    Width = frmAction.Width
    Height = frmAction.Height
    Top = frmAction.Top
    Left = frmAction.Left
    Call wpara.ControlBorderless(Me, 3, wpara.FrmCaptionHeight / Screen.TwipsPerPixelY + 3)
    mnuDatei.Caption = Space(2) + mnuDatei.Caption
Else
    Width = Screen.Width - (450 * wpara.BildFaktor)
    Height = Screen.Height - (450 * wpara.BildFaktor)
    Top = (Screen.Height - Height) / 2
    Left = (Screen.Width - Width) / 2
End If
'Width = frmAction.ScaleWidth - (450 * wpara.BildFaktor)
'Height = frmAction.ScaleHeight - (450 * wpara.BildFaktor)
'Top = (Screen.Height - Height) / 2
'Left = (Screen.Width - Width) / 2

With picSave
    .Left = 0
    .Top = 0
    .Width = ScaleWidth
    .Height = ScaleHeight
    .ZOrder 0
    .Visible = True
End With

h$ = ""
Set opToolbar = New clsToolbar
'Call opToolbar.InitToolbar(Me, INI_DATEI, INI_SECTION, h$)
If (para.Newline) Then
    Call opToolbar.InitToolbar(Me, App.EXEName, INI_SECTION, h)
Else
    Call opToolbar.InitToolbar(Me, INI_DATEI, INI_SECTION, h)
End If

cmdToolbar(0).ToolTipText = "ESC Zurück: Zurückschalten auf vorige Bildschirmmaske"
cmdToolbar(1).ToolTipText = "F2"
cmdToolbar(2).ToolTipText = "F3"
cmdToolbar(3).ToolTipText = "F4"
cmdToolbar(4).ToolTipText = "F5"
cmdToolbar(5).ToolTipText = "F6"
cmdToolbar(6).ToolTipText = "F7"
cmdToolbar(7).ToolTipText = "F8"
cmdToolbar(8).ToolTipText = "F9"
cmdToolbar(9).ToolTipText = "shift+F2"
cmdToolbar(10).ToolTipText = "shift+F3"
cmdToolbar(11).ToolTipText = "shift+F4"
cmdToolbar(12).ToolTipText = "shift+F5"
cmdToolbar(13).ToolTipText = "shift+F6"
cmdToolbar(14).ToolTipText = "shift+F7"
cmdToolbar(15).ToolTipText = "shift+F8"
cmdToolbar(16).ToolTipText = "shift+F9"
'cmdToolbar(19).ToolTipText = "Programm beenden"

If (KontrollenModus% = 0) Then
    mnuBearbeitenInd(MENU_F5).Caption = "Interne Streichung"
End If

On Error Resume Next
For i% = MENU_F2 To MENU_SF9
    If (i% < MENU_SF2) Then
        j% = i% + 1
    Else
        j% = i%
    End If
    h$ = mnuBearbeitenInd(i%).Caption
    ind% = InStr(h$, "&")
    If (ind% > 0) Then
        h$ = Left$(h$, ind% - 1) + Mid$(h$, ind% + 1)
    End If
    cmdToolbar(j%).ToolTipText = cmdToolbar(j%).ToolTipText + " " + h$
Next i%
On Error GoTo DefErr



Call wpara.InitFont(Me)
Call HoleIniWerte

Set InfoMain = New clsInfoBereich
Call InfoMain.InitInfoBereich(flxInfo(0), INI_DATEI, INFO_SECTION)
Call InfoMain.ZeigeInfoBereich("", False)
flxInfo(0).row = 0
flxInfo(0).col = 0

Set opBereich = New clsOpBereiche
Call opBereich.InitBereich(Me, opToolbar)
opBereich.ArbeitTitel = False
opBereich.ArbeitLeerzeileOben = False
opBereich.ArbeitWasDarunter = True
opBereich.InfoTitel = False
opBereich.InfoZusatz = ArtikelStatistik%
opBereich.InfoAnzZeilen = InfoMain.AnzInfoZeilen
opBereich.AnzahlButtons = 0 '-2

mnuZusatzInfo.Checked = ArtikelStatistik%

ProgrammModus% = 0

KontrollenSort% = 0
KontrollenTyp% = 0
If (KontrollenModus% = 0) Then
    KontrollenSortStr$(0) = "Sortierung alphabetisch"
    KontrollenSortStr$(1) = "Sortierung nach PZN"
    KontrollenSortStr$(2) = "Sortierung nach WG+Alphabet"
    
    KontrollenTypStr$(0) = "Standard"
    KontrollenTypStr$(1) = "Preise"
    KontrollenTypStr$(2) = "Statistik"
    KontrollenTypStr$(3) = "Lagerwert"
    KontrollenTypStr$(4) = "Umsatzliste Ek+Vk"
Else
    KontrollenSortStr$(0) = "Sortierung nach Gruppen"
    KontrollenSortStr$(1) = "Sortierung alphabetisch"
    KontrollenSortStr$(2) = "Sortierung nach Verfalldaten"
End If

'mnuBearbeitenInd(MENU_F3).Enabled = (AnzOpPartner% > 1)
'mnuBearbeitenInd(MENU_SF3).Enabled = (AnzOpPartner% > 1)
'cmdToolbar(MENU_F3 + 1).Enabled = (AnzOpPartner% > 1)
'cmdToolbar(MENU_SF3).Enabled = (AnzOpPartner% > 1)

With flxarbeit(0)
    .Cols = 19
    .Rows = 2
    .FixedRows = 1
    .FormatString = "<PZN|<SRT|<Name|>Menge|^Meh|^S|^IntS|^Ku/La|>l.LiefDat|^Verfall1|>Bestand1|^Verfall2|>Bestand2|^Lac|>POS|^Korr|||"
    
    If (KontrollenModus% = 0) Then
'        Call HoleArtikelListe
        .SelectionMode = flexSelectionByRow
    Else
'        Call HoleVerfallListe
        .SelectionMode = flexSelectionFree
    End If
    
End With
        

mnuBearbeitenInd(MENU_SF6).Enabled = Rowa%
cmdToolbar(MENU_SF6).Enabled = Rowa%

If (KontrollenModus% <> 1) Or (KontrollenTyp% <> 0) Then
    mnuBearbeitenInd(MENU_SF4).Enabled = False
    cmdToolbar(MENU_SF4).Enabled = False
    mnuBearbeitenInd(MENU_SF7).Enabled = False
    cmdToolbar(MENU_SF7).Enabled = False
    mnuBearbeitenInd(MENU_SF8).Enabled = False
    cmdToolbar(MENU_SF8).Enabled = False
End If

If (para.Newline) Then
    mnuToolbar.Visible = False
    mnuNlToolbar.Visible = True
    mnuNlToolbarInd(opToolbar.Size).Checked = True
End If

Call WechselModus(1)
Call WechselModus(0)

Call InitAnimation

'HochfahrenAktiv% = False
picBack(0).Visible = True

Call WheelHook(Me.hWnd)

Call DefErrPop
End Sub

Private Sub Form_Unload(Cancel As Integer)
Call WheelUnHook(Me.hWnd)
End Sub

Private Sub lblarbeit_DragDrop(index As Integer, Source As Control, X As Single, y As Single)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("lblarbeit_DragDrop")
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
Call opToolbar.Move(lblArbeit(index), picBack(index), Source, X, y)
Call DefErrPop
End Sub

Private Sub lblInfo_DragDrop(index As Integer, Source As Control, X As Single, y As Single)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("lblInfo_DragDrop")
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
Call opToolbar.Move(lblInfo(index), picBack(index), Source, X, y)
Call DefErrPop
End Sub

Private Sub mnuBearbeitenInd_Click(index As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("mnuBearbeitenInd_Click")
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
Dim i%, erg%, row%, col%, ind%, ret%, OrgLief%
Dim l&, TaskId&
Dim h$, mErg$, pzn$, txt$, Jetzt$, iLifDat$

If (para.Newline) Then
    ind = index
    If (ind <= MENU_F9) Then
        ind = ind + 1
    End If
    Call opToolbar.Click(-ind)
End If

With flxarbeit(0)
    pzn$ = .TextMatrix(.row, 0)
    txt$ = Trim(.TextMatrix(.row, 2)) + "  " + Trim(.TextMatrix(.row, 3)) + .TextMatrix(.row, 4)
End With

Select Case index

    Case MENU_F2
        If (ProgrammModus% = 1) Then
            If (ActiveControl.Name = flxInfo(0).Name) Then
                Call InfoMain.InsertInfoBelegung(flxInfo(0).row)
                opBereich.InfoAnzZeilen = InfoMain.AnzInfoZeilen
                Call opBereich.RefreshBereich
                Call ZeigeInfo
            End If
        Else
            If (KontrollenModus% = 0) Then
                frmListArt.Show 1
                If (VerfallBis% > 0) Then
                    Call HoleArtikelListe
                End If
            Else
                KontrollenTyp% = 0
                frmVerfallPara.Show 1
                If (VerfallBis% > 0) Then
                    FortschrittModus% = 1
                    frmFortschritt.Show 1
'                    Call SpeicherVerfallListe
                    Call HoleVerfallListe
                End If
            End If
        End If
    
    Case MENU_F3
        If (KontrollenModus% = 0) Then
            KontrollenTyp% = (KontrollenTyp% + 1) Mod 5
            Call ChangeArtikelListe
        Else
            cmdToolbar(MENU_SF3).Value = True
        End If
    
    Case MENU_F5
        If (ProgrammModus% = 1) Then
            If (ActiveControl.Name = flxInfo(0).Name) Then
                Call InfoMain.LoescheInfoBelegung(flxInfo(0).row, (flxInfo(0).col - 1) \ 2)
                opBereich.InfoAnzZeilen = InfoMain.AnzInfoZeilen
                Call opBereich.RefreshBereich
                Call ZeigeInfo
            End If
        ElseIf (KontrollenModus% = 0) Then
            Call InterneStreichung(pzn$)
        Else
            Call ChangeVerfallDatum("0000")
        End If
        
    Case MENU_F6
        Call DruckeVerfallListe
    
    Case MENU_F7
        If (KontrollenModus% = 0) Then
        Else
            Call UpdateVerfallListe
            Call HoleVerfallListe
        End If
        
    Case MENU_F8
        If (ProgrammModus% = 1) Then
            If (ActiveControl.Name = flxInfo(0).Name) Then
                col% = flxInfo(0).col
                If (col% > 0) And (col% Mod 2) Then
                    row% = flxInfo(0).row
                    If (InfoMain.Bezeichnung(row%, (col% - 1) \ 2) <> "") Then
                        Call EditInfoName
                    End If
                End If
            End If
        Else
            Call ZusatzFenster(ZUSATZ_ARTIKEL, pzn$, txt$)
        End If
    
    Case MENU_SF2
        Call AnzeigeFenster(TEXT_BESTELLSTATUS, pzn$, txt$)
    
    Case MENU_SF3
        KontrollenSort% = (KontrollenSort% + 1) Mod 3
        If (KontrollenModus% = 0) Then
            Call SortArtikelListe
        Else
            Call SortVerfallListe
        End If
        
    Case MENU_SF4
        Call CopyVerfallDatum
    
    Case MENU_SF5
        Call ZeigeStatistik(pzn$)
        
    Case MENU_SF6
        If (LagerOk) Then
            If (KontrollenModus% = 0) Then
                erg = AuslagernArtikelListe
            Else
                erg = AuslagernVerfallListe
            End If
            If (erg) Then
                TaskId& = Shell("WinLager.exe A", vbNormalFocus)
                frmAction.mnuBeenden_Click
            End If
        Else
            If (KontrollenModus% = 0) Then
                Call AuslagernArtikelListeAlt
            Else
                Call AuslagernVerfallListeAlt
            End If
            TaskId& = Shell("RowaEdit.exe", vbNormalFocus)
            frmAction.mnuBeenden_Click
        End If
    
    Case MENU_SF7
        If (KontrollenModus% = 0) Then
        Else
            KontrollenTyp% = 1
            frmVerfallPara.Show 1
            If (VerfallBis% > 0) Then
                FortschrittModus% = 1
                frmFortschritt.Show 1
'                    Call SpeicherVerfallListe
                Call HoleVerfallListe
            Else
                KontrollenTyp% = 0
            End If
        End If
    
    Case MENU_SF8
        Call OhneVerfallDatum

    Case MENU_SF9
End Select

Call DefErrPop
End Sub

Private Sub mnuBearbeitenLayout_Click()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("mnuBearbeitenLayout_Click")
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

If (ProgrammModus% = 0) Then
    Call WechselModus(1)
Else
    Call WechselModus(0)
End If

Call DefErrPop
End Sub

Private Sub mnuZusatzinfo_Click()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("mnuZusatzInfo_Click")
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

If (mnuZusatzInfo.Checked) Then
    mnuZusatzInfo.Checked = False
Else
    mnuZusatzInfo.Checked = True
End If

opBereich.InfoZusatz = mnuZusatzInfo.Checked

If (opBereich.InfoZusatz) Then
    h$ = "J"
Else
    h$ = "N"
End If
l& = WritePrivateProfileString(INI_SECTION, "ArtikelStatistik", h$, INI_DATEI)

opBereich.RefreshBereich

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
Dim i%, ind%, h$

If (picToolTip.Visible = True) Then
    picToolTip.Visible = False
End If

If (Shift And vbCtrlMask And (KeyCode <> 17)) Then
    ind% = -1
    Select Case KeyCode
        Case vbKeyF2
            ind% = 1
        Case vbKeyF3
            ind% = 2
        Case vbKeyF4
            ind% = 3
        Case vbKeyF5
            ind% = 4
        Case vbKeyF6
            ind% = 5
        Case vbKeyF7
            ind% = 6
        Case vbKeyF8
            ind% = 7
        Case vbKeyF9
            ind% = 8
'        Case vbKeyF11
'            ind% = 9
    End Select
    If ((Shift And vbShiftMask) And (ind% > 0)) Then
        ind% = ind% + 8
    End If
    If (ind% >= 0) Then
        h$ = cmdToolbar(ind%).ToolTipText
        picToolTip.Width = picToolTip.TextWidth(h$ + "x")
        picToolTip.Height = picToolTip.TextHeight(h$) + 45
        picToolTip.Left = picToolbar.Left + cmdToolbar(ind%).Left
        picToolTip.Top = picToolbar.Top + picToolbar.Height + 60
        picToolTip.Visible = True
        picToolTip.Cls
        picToolTip.CurrentX = 2 * Screen.TwipsPerPixelX
        picToolTip.CurrentY = 0
        picToolTip.Print h$
        KeyCode = 0
    End If
End If

Call DefErrPop
End Sub

Private Sub Form_Resize()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("Form_Resize")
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
Dim i%, cmdToolSize%, lblStatusSize%, versatz%
Dim c As Control

On Error Resume Next

If (HochfahrenAktiv%) And (Me.Visible = False) Then
    Call DefErrPop: Exit Sub
End If

If (Me.WindowState = vbMinimized) Then Call DefErrPop: Exit Sub

Call opBereich.ResizeWindow
If (HochfahrenAktiv%) Then
    HochfahrenAktiv% = 0
    If (KontrollenModus% = 0) Then
        If (Dir("menglist.dat") = "") Or (StammdatenListe$ <> "") Then
            cmdToolbar(MENU_F2 + 1).Value = True
        Else
            Call HoleArtikelListe
        End If
    Else
        If (Dir("haltbar.dat") = "") Then
            cmdToolbar(MENU_F2 + 1).Value = True
        Else
            Call HoleVerfallListe
        End If
    End If
End If

picSave.Visible = False

Call DefErrPop
End Sub

Private Sub mnuBeenden_Click()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("mnuBeenden_Click")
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
cmdEsc(0).Value = True
Call DefErrPop
End Sub

Private Sub mnuNlToolbarInd_Click(index As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("mnuNlToolbarInd_Click")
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

opToolbar.Size = index
For i = 0 To 2
    mnuNlToolbarInd(i).Checked = (i = index)
Next i

Call DefErrPop
End Sub

Private Sub mnuToolbarGross_Click()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("mnuToolbarGross_Click")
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

If (opToolbar.BigSymbols) Then
    opToolbar.BigSymbols = False
Else
    opToolbar.BigSymbols = True
End If

Call DefErrPop
End Sub

Private Sub mnuToolbarLabels_Click()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("mnuToolbarLabels_Click")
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
If (opToolbar.Labels) Then
    opToolbar.Labels = False
Else
    opToolbar.Labels = True
End If

Call DefErrPop
End Sub

Private Sub mnuToolbarPositionInd_Click(index As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("mnuToolbarPositionInd_Click")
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

opToolbar.Position = index

Call DefErrPop
End Sub

Private Sub mnuToolbarVisible_Click()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("mnuToolbarVisible_Click")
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
If (opToolbar.Visible) Then
    opToolbar.Visible = False
    mnuToolbarVisible.Caption = "Einblenden"
Else
    opToolbar.Visible = True
    mnuToolbarVisible.Caption = "Ausblenden"
End If

Call DefErrPop
End Sub

Private Sub picBack_DragDrop(index As Integer, Source As Control, X As Single, y As Single)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("picBack_DragDrop")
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
Call opToolbar.Move(picBack(index), picBack(index), Source, X, y)
Call DefErrPop
End Sub

Public Sub cmdOk_Click(index As Integer)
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
Dim row%, col%
Dim h$

If (ProgrammModus% = 1) Then
    If (ActiveControl.Name = flxInfo(0).Name) Then
        With flxInfo(0)
            row% = .row
            col% = .col
            h$ = RTrim(.text)
        End With
        If (col% Mod 2) Then
            Call InfoMain.EditInfoBelegung
            Call ZeigeInfo
        End If
    End If
ElseIf (ActiveControl.Name = flxarbeit(0).Name) Then
    Call EditSatz
ElseIf (ActiveControl.Name = flxInfo(0).Name) Then
    With flxInfo(0)
        row% = .row
        col% = .col
        h$ = RTrim(.text)
    End With
    If (col% = 0) Then
'        Call ActProgram.cmdOkClick(h$)
    End If
End If

Call DefErrPop
End Sub

Public Sub ZeigeInfo()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("ZeigeInfo")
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
Dim row%, iRow%, iCol%
Dim pzn$
    
If (Me.Visible = False) Then Call DefErrPop: Exit Sub

If (flxarbeit(0).Rows < 2) Then Call DefErrPop: Exit Sub
row% = flxarbeit(0).row
pzn$ = RTrim$(flxarbeit(0).TextMatrix(row%, 0))
If (pzn$ = "XXXXXXX") Then Call DefErrPop: Exit Sub
'If (Len(pzn$) <> 7) Then Call DefErrPop: Exit Sub
If (Val(pzn$) = 0) Then Call DefErrPop: Exit Sub
'pzn$ = KorrPzn$(pzn$)

row% = flxarbeit(0).row
iRow% = flxInfo(0).row
iCol% = flxInfo(0).col
Call InfoMain.ZeigeInfoBereich(pzn$, True)
'If (ActiveControl.Name <> flxInfo(0).Name) And (ProgrammChar$ <> "B") Then
'    Call ZeigeInfoBereichAdd(flxarbeit(0).TextMatrix(row%, 10), 0)
'End If
flxInfo(0).row = iRow%
flxInfo(0).col = iCol%

If (opBereich.InfoZusatz) Then
    Call opBereich.ZeigeInfoZusatz(pzn$)
End If

'SQLStr$ = "SELECT * FROM Artikel WHERE PZN = " + pzn
''    SQLStr = SQLStr + " AND LagerKz<>0"
'FabsErrf = Artikel.OpenRecordset(ArtikelRec, SQLStr)
'ArtikelRec.Close
FabsErrf = 0

If (FabsErrf = 0) Then
    mnuBearbeitenInd(MENU_SF5).Enabled = True
Else
    mnuBearbeitenInd(MENU_SF5).Enabled = False
End If
cmdToolbar(12).Enabled = mnuBearbeitenInd(MENU_SF5).Enabled
Call opToolbar.ShowToolbar

Call DefErrPop
End Sub

Sub ZeigeInfoBereichAdd(sLifDat$, index%)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("ZeigeInfoBereichAdd")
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
Dim j%, Lief%
Dim h$, h2$, h3$

h3$ = ""

With flxInfo(index%)
    .Redraw = False
    
    .row = 0
    .col = 0
    .CellFontBold = True
    .CellForeColor = .ForeColor
    
    Lief% = Asc(sLifDat$)
    If (LieferantenDbOk) Then
        h = ""
        SQLStr$ = "SELECT * FROM Lieferanten WHERE LiefNr =" + Str$(Lief%)
        LieferantenRec.Open SQLStr, Lieferanten.ActiveConn
        If (LieferantenRec.RecordCount <> 0) Then
            h$ = RTrim(CheckNullStr(LieferantenRec!kurz))
        End If
        LieferantenRec.Close
    Else
        lif.GetRecord (Lief% + 1)
        h$ = RTrim$(lif.kurz)
    End If
    h$ = h$ + " ("
    h2$ = Mid$(sLifDat$, 2, 6)
    h$ = h$ + Left$(h2$, 2) + "." + Mid$(h2$, 3, 2) + "." + Right$(h2$, 2)
    h2$ = Mid$(sLifDat$, 8, 4)  ' Format(CVI(Mid$(sLifDat$, 8, 2)), "0000")
    h$ = h$ + " " + Left$(h2$, 2) + ":" + Mid$(h2$, 3)
    h$ = h$ + ")"
    .TextMatrix(0, 0) = h$
    
'    .row = 1
'    .col = 0
'    .CellFontBold = True
'    .CellForeColor = .ForeColor
'    .CellAlignment = flexAlignLeftCenter
'    .TextMatrix(1, 0) = flxarbeit(Index%).TextMatrix(flxarbeit(Index%).row, 25)
'
'    .row = 2
'    .col = 0
'    .CellFontBold = True
'    .CellForeColor = vbBlue
'    .TextMatrix(2, 0) = h3$
'
'    j% = 4
'    Do While (j% <= ParentInfo.AnzInfoZeilen%)
'        .TextMatrix(j% - 1, 0) = ""
'        j% = j% + 1
'    Loop
    
    .Redraw = True
End With

Call DefErrPop
End Sub

Sub SelectZeile(SearchLetter$)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("SelectZeile")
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
Dim i%, gef%
Dim ch$
        
gef% = -1
With flxarbeit(0)
    For i% = (.row + 1) To (.Rows - 1)
        ch$ = Left$(.TextMatrix(i%, 2), 1)
        If (ch$ = SearchLetter$) Then
            gef% = i%
            Exit For
        End If
    Next i%
    
    If (gef% < 0) Then
        For i% = 1 To (.row - 1)
            ch$ = Left$(.TextMatrix(i%, 2), 1)
            If (ch$ = SearchLetter$) Then
                gef% = i%
                Exit For
            End If
        Next i%
    End If
        
    If (gef% > 0) Then
        Call HighlightZeile(True)
        .row = gef%
        .col = 5
        
        If (.row < .TopRow) Then
            .TopRow = .row
        Else
            If (.row >= (.TopRow + opBereich.ArbeitAnzZeilen - 2)) Then
                .TopRow = .row - opBereich.ArbeitAnzZeilen + 2
            End If
    '        While ((.row - .TopRow) >= (ParentBereich.ArbeitAnzZeilen - 1))
    '            .TopRow = .TopRow + 1
    '        Wend
        End If
        Call HighlightZeile
'        Call FormKurzInfo
    End If
End With

Call DefErrPop
End Sub

Private Sub opToolbar_Resized()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("opToolbar_Resized")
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
Call opBereich.ResizeWindow
Call DefErrPop
End Sub

Sub RefreshBereichsFlexSpalten()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("RefreshBereichsFlexSpalten")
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
Dim i%, j%, spBreite%, iColWidth%
Dim sp&
Dim FormStr$
            
With flxarbeit(0)
    For i% = .Font.Size To 5 Step -1
        Font.Size = i%
        If (TextWidth(String(100, "X")) < .Width) Then
            Exit For
        End If
    Next i%
    .Font.Size = Font.Size

    Font.Bold = True
    
    If (KontrollenModus% = 0) Then
        FormStr$ = "<Pzn||<Artikel|>|<|^Wg|"
        Select Case KontrollenTyp%
            Case 0
                FormStr$ = FormStr$ + "^S|^Rez|>vBM|>BM|>MM|>l.Ldat|>l.Lmenge|^*|>Lief|>POS|^iS||"
                .Cols = 19
            Case 1
                If (para.Land = "D") Then
                    FormStr$ = FormStr$ + ">Aep|>Festbetr.|>Avp||"
                Else
                    FormStr$ = FormStr$ + ">Aep|>Kp|>Avp||"
                End If
                .Cols = 11
            Case 2
                FormStr$ = FormStr$ + StatistikHeader$ + ">POS||"
                .Cols = 16
            Case 3
                FormStr$ = FormStr$ + ">Aep|>POS|>Lagerwert||"
                .Cols = 11
            Case 4
                FormStr$ = FormStr$ + ">Aep|>Avp|>" + Format(Year(Now) - 1, "0000") + "|>AepWert|>AvpWert|>" + Format(Year(Now), "0000") + "|>AepWert|>AvpWert|>Gesamt|>AepWert|>AvpWert||"
        End Select
        .FormatString = FormStr$
        
        .ColWidth(0) = TextWidth(String(7, "X"))
        .ColWidth(1) = 0
        .ColWidth(2) = 0
        .ColWidth(3) = TextWidth(String(5, "9"))
        .ColWidth(4) = TextWidth(String(2, "X"))
        .ColWidth(5) = TextWidth(String(3, "9"))
        
        Select Case KontrollenTyp%
            Case 0
                .ColWidth(6) = TextWidth(String(2, "X"))
                .ColWidth(7) = TextWidth(String(3, "X"))
                .ColWidth(8) = TextWidth(String(4, "9"))
                .ColWidth(9) = TextWidth(String(4, "9"))
                .ColWidth(10) = TextWidth(String(4, "9"))
                .ColWidth(11) = TextWidth("99.99.99")
                .ColWidth(12) = TextWidth(String(7, "9"))
                .ColWidth(13) = TextWidth(String(2, "X"))
                .ColWidth(14) = TextWidth(String(4, "9"))
                .ColWidth(15) = TextWidth(String(4, "9"))
                .ColWidth(16) = TextWidth(String(2, "X"))
            
            Case 1
                .ColWidth(6) = TextWidth(String(8, "9"))
                .ColWidth(7) = TextWidth(String(8, "9"))
                .ColWidth(8) = TextWidth(String(8, "9"))
                
            Case 2
                For i% = 6 To 13
                    .ColWidth(i%) = TextWidth(String(5, "9"))
                Next i%
                .ColWidth(14) = TextWidth(String(5, "9"))
            
            Case 3
                .ColWidth(6) = TextWidth(String(8, "9"))
                .ColWidth(7) = TextWidth(String(5, "9"))
                .ColWidth(8) = TextWidth(String(10, "9"))
            
            Case 4
                .ColWidth(5) = 0
                .ColAlignment(5) = flexAlignRightCenter
                
                For i% = 6 To 7
                    .ColWidth(i%) = TextWidth(String(6, "9"))
                Next i%
                For i% = 8 To 16
                    .ColWidth(i%) = TextWidth(String(9, "9"))
                Next i%
                .ColWidth(8) = TextWidth(String(6, "9"))
                .ColWidth(11) = TextWidth(String(6, "9"))
                .ColWidth(14) = TextWidth(String(6, "9"))

'            Case 5
'                .ColWidth(6) = TextWidth("99.99.99")
'                .ColWidth(7) = TextWidth(String(7, "9"))
'                .ColWidth(8) = TextWidth(String(7, "9"))
'                .ColWidth(9) = TextWidth(String(7, "X"))
            
        End Select
            
        .ColWidth(.Cols - 2) = 0
        .ColWidth(.Cols - 1) = wpara.FrmScrollHeight
        
    Else
    
        .ColWidth(0) = 0 ' TextWidth(String(7, "9"))
        .ColWidth(1) = 0
        .ColWidth(2) = 0
        .ColWidth(3) = TextWidth(String(5, "9"))
        .ColWidth(4) = TextWidth(String(3, "X"))
        .ColWidth(5) = TextWidth(String(2, "X"))
        .ColWidth(6) = TextWidth(String(4, "X"))
        .ColWidth(7) = TextWidth(String(4, "X"))
        .ColWidth(8) = TextWidth(String(7, "9"))
        .ColWidth(9) = TextWidth(String(8, "9"))
        .ColWidth(10) = TextWidth(String(8, "9"))
        .ColWidth(11) = TextWidth(String(8, "9"))
        .ColWidth(12) = TextWidth(String(8, "9"))
        .ColWidth(13) = TextWidth(String(3, "X"))
        .ColWidth(14) = TextWidth(String(4, "9"))
        .ColWidth(15) = TextWidth(String(6, "9"))
        .ColWidth(16) = 0
        .ColWidth(17) = 0
        .ColWidth(18) = wpara.FrmScrollHeight
        
        If (VerfallDbOk = 0) Then
            .ColWidth(10) = 0
            .ColWidth(12) = 0
        End If
    End If
    
    spBreite% = 0
    For i% = 0 To (.Cols - 1)
        If (.ColWidth(i%) > 0) And (i% < (.Cols - 1)) Then
            .ColWidth(i%) = .ColWidth(i%) + TextWidth("X")
        End If
        spBreite% = spBreite% + .ColWidth(i%)
    Next i%
    iColWidth% = .Width - spBreite% - 90
    If (iColWidth% < 0) Then
        iColWidth% = 0
    End If
    .ColWidth(2) = iColWidth%
    
    Font.Bold = False
End With
    
With flxInfo(0)
'    sp& = .Width / 8
'    .ColWidth(0) = 2 * sp&
'    For i% = 1 To 6
'        .ColWidth(i%) = sp&
'    Next i%
    sp& = .Width / 6
    .ColWidth(0) = 0
    For i% = 1 To 6
        .ColWidth(i%) = sp&
    Next i%
End With
        
'With flxInfoZusatz(0)
'    .Cols = 15
'    sp& = .Width / 15 + 15
'    For i% = 0 To 14
'        .ColWidth(i%) = sp&
'    Next i%
'End With
        
Call DefErrPop
End Sub

Function StatistikHeader$()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("StatistikHeader$")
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
Dim i%, monat%
Dim xAnfang&, Termin&, jahr&
Dim ret$

xAnfang& = Year(Now) * 12 + Month(Now) + 1
For i% = 8 To 1 Step -1
    Termin& = xAnfang& - i%
    jahr& = (Termin& - 1) \ 12
    monat% = Termin& - (jahr& * 12)
    ret$ = ret$ + ">"
    ret$ = ret$ + Right$("00" + Format(jahr&, "0"), 2)
    ret$ = ret$ + "/"
    ret$ = ret$ + Right$("00" + Format(monat%, "0"), 2)
    ret$ = ret$ + "|"
Next i%

StatistikHeader$ = ret$

Call DefErrPop
End Function

Sub RefreshBereichsControlsAdd()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("RefreshBereichsControlsAdd")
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
Dim i%, wi%

With flxSummen
    .Top = flxarbeit(0).Top + flxarbeit(0).Height
    .Left = flxarbeit(0).Left
    .Height = opBereich.ZeilenHoeheY
'    If (para.Newline = 0) Then
        .Height = .Height + 90
'    End If
    .Width = flxarbeit(0).Width

    If (KontrollenTyp% = 3) Then
        .Cols = 5
        .Rows = 1
        .FixedCols = 0
        .FixedRows = 0
        .Rows = 1
        .row = 0
        
        wi% = 0
        For i% = 0 To 6
            wi% = wi% + flxarbeit(0).ColWidth(i%)
        Next i%
        .ColWidth(0) = wi%
        For i% = 7 To 10
            .ColWidth(i% - 6) = flxarbeit(0).ColWidth(i%)
        Next i%
        
        .FillStyle = flexFillRepeat
        .col = 0
        .row = .FixedRows
        .ColSel = .Cols - 1
        .RowSel = .Rows - 1
        If (para.Newline) Then
            .CellBackColor = RGB(199, 176, 123)
        Else
            .CellBackColor = vbWhite
        End If
        
        .col = 1
        .row = .FixedRows
        .ColSel = .col + 1
        .RowSel = .Rows - 1
        If (para.Newline) Then
            .CellBackColor = RGB(232, 217, 172)
        Else
            .CellBackColor = .BackColor
        End If
        .FillStyle = flexFillSingle
'
'        .col = 4
'        .row = .FixedRows
'        .ColSel = .col + 2
'        .RowSel = .Rows - 1
'        .CellBackColor = wpara.FarbeDunklerBereich
'
'        .col = 7
'        .row = .FixedRows
'        .ColSel = .col + 2
'        .RowSel = .Rows - 1
'        .CellBackColor = RGB(190, 190, 190)
'        .FillStyle = flexFillSingle
        
        .ColAlignment(0) = flexAlignLeftCenter
        For i% = 1 To (.Cols - 1)
            .ColAlignment(i%) = flexAlignRightCenter
        Next i%
        
        .GridLines = flexGridFlat
    ElseIf (KontrollenTyp% = 4) Then
        .Cols = 12
        .Rows = 1
        .FixedCols = 0
        .FixedRows = 0
        .Rows = 1
        .row = 0
        
        wi% = 0
        For i% = 0 To 7
            wi% = wi% + flxarbeit(0).ColWidth(i%)
        Next i%
        .ColWidth(0) = wi%
        For i% = 8 To 18
            .ColWidth(i% - 7) = flxarbeit(0).ColWidth(i%)
        Next i%
        
        .FillStyle = flexFillRepeat
        .col = 0
        .row = .FixedRows
        .ColSel = .Cols - 1
        .RowSel = .Rows - 1
        If (para.Newline) Then
            .CellBackColor = RGB(199, 176, 123)
        Else
            .CellBackColor = vbWhite
        End If
        
        .col = 1
        .row = .FixedRows
        .ColSel = .col + 2
        .RowSel = .Rows - 1
        .CellBackColor = RGB(190, 190, 190)
    
        .col = 4
        .row = .FixedRows
        .ColSel = .col + 2
        .RowSel = .Rows - 1
        .CellBackColor = wpara.FarbeDunklerBereich
    
        .col = 7
        .row = .FixedRows
        .ColSel = .col + 2
        .RowSel = .Rows - 1
        .CellBackColor = RGB(190, 190, 190)
        .FillStyle = flexFillSingle
        
        .ColAlignment(0) = flexAlignLeftCenter
        For i% = 1 To (.Cols - 1)
            .ColAlignment(i%) = flexAlignRightCenter
        Next i%
        
        .GridLines = flexGridFlat
    End If
    flxSummen.Visible = (KontrollenTyp% >= 3)
End With

Call DefErrPop
End Sub

Sub RefreshBereichsFarbenAdd()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("RefreshBereichsFarbenAdd")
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

On Error Resume Next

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
Dim i%, ind%, iVal%
Dim l&, f&
Dim h$, h2$, Key$
    
h$ = "N"
l& = GetPrivateProfileString(INI_SECTION, "ArtikelStatistik", "N", h$, 2, INI_DATEI)
h$ = Left$(h$, l&)
If (h$ = "J") Then
    ArtikelStatistik% = True
Else
    ArtikelStatistik% = False
End If
    
Call DefErrPop
End Sub

Sub EditInfoName()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("EditInfoName")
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
Dim EditRow%, EditCol%
Dim h2$

EditModus% = 1

EditRow% = flxInfo(0).row
EditCol% = flxInfo(0).col

Load frmEdit

With frmEdit
    .Left = picBack(0).Left + flxInfo(0).Left + flxInfo(0).ColPos(EditCol%) + 45
    .Left = .Left + Me.Left + wpara.FrmBorderHeight
    .Top = picBack(0).Top + flxInfo(0).Top + EditRow% * flxInfo(0).RowHeight(0)
    .Top = .Top + Me.Top + wpara.FrmBorderHeight + wpara.FrmCaptionHeight + wpara.FrmMenuHeight
    .Width = flxInfo(0).ColWidth(EditCol%)
    .Height = frmEdit.txtEdit.Height 'flxarbeit(0).RowHeight(1)
End With
With frmEdit.txtEdit
    .Width = frmEdit.ScaleWidth
    .Left = 0
    .Top = 0
    h2$ = InfoMain.Bezeichnung(EditRow%, (EditCol% - 1) \ 2)
    .text = h2$
    .BackColor = vbWhite
    .Visible = True
End With

frmEdit.Show 1
           
If (EditErg%) Then
    If (Trim$(EditTxt$) <> "") Then
        InfoMain.Bezeichnung(EditRow%, (EditCol% - 1) \ 2) = EditTxt$
        Call ZeigeInfo
    End If
End If

Call DefErrPop
End Sub

'Sub ToolbarUpdateFlag(tbStatus%)
''DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
'Call DefErrFnc("ToolbarUpdateFlag")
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
'Call opToolbar.UpdateFlag(tbStatus%)
'Call DefErrPop
'End Sub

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
Dim i%, ind%, lInd%, rInd%, EditCol%, aRow%, m%, aMeng%, iKalk%, mw%, Aufschl%, aCol%, iKalkModus%
Dim iLief%
Dim KalkAvp#
Dim KalkText$, Col1$
Dim h$, h2$
            
EditCol% = flxarbeit(0).col
If (KontrollenModus% = 1) And (KontrollenTyp% = 0) And (EditCol% = 15) Then
            
    With flxarbeit(0)
        aRow% = .row
        .row = 0
        .CellFontBold = True
        .row = aRow%
    End With
            
    Load frmEdit
    
    With frmEdit
        .Left = picBack(0).Left + flxarbeit(0).Left + flxarbeit(0).ColPos(EditCol%) + 45
        .Left = .Left + Left + wpara.FrmBorderHeight
        .Top = picBack(0).Top + flxarbeit(0).Top + (flxarbeit(0).row - flxarbeit(0).TopRow + 1) * flxarbeit(0).RowHeight(0)
        .Top = .Top + Top + wpara.FrmBorderHeight + wpara.FrmCaptionHeight + wpara.FrmMenuHeight
        .Width = flxarbeit(0).ColWidth(EditCol%)
        .Height = frmEdit.txtEdit.Height 'flxarbeit(0).RowHeight(1)
    End With
    With frmEdit.txtEdit
        .Width = frmEdit.ScaleWidth
'            .Height = frmEdit.ScaleHeight
        .Left = 0
        .Top = 0
        h2$ = flxarbeit(0).TextMatrix(flxarbeit(0).row, EditCol%)
        .text = h2$
        .MaxLength = 4
        .BackColor = vbWhite
        .Visible = True
    End With
   
    EditModus% = EDIT_ABLAUF
    
    frmEdit.Show 1
            
    With flxarbeit(0)
        aRow% = .row
        .row = 0
        .CellFontBold = False
        .row = aRow%
            
        If (EditErg%) Then
            .TextMatrix(.row, EditCol%) = EditTxt$
    
            HALTBAR% = FileOpen("haltbar.dat", "RW")
            Seek #HALTBAR%, Val(.TextMatrix(.row, 17)) * Len(VerfallRec) + 1
            Get #HALTBAR%, , VerfallRec
            VerfallRec.nabl = EditTxt$
            Seek #HALTBAR%, Val(.TextMatrix(.row, 17)) * Len(VerfallRec) + 1
            Put #HALTBAR%, , VerfallRec
            Close #HALTBAR%
        
            If (.row < .Rows - 1) Then
                .row = .row + 1
            End If
            If (.row >= (.TopRow + opBereich.ArbeitAnzZeilen - 2)) Then
                .TopRow = .row - opBereich.ArbeitAnzZeilen + 2
            End If
            Call HighlightZeile
        End If
    End With

End If

Call DefErrPop
End Sub

Sub CopyVerfallDatum()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("CopyVerfallDatum")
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
Dim EditCol%
Dim h$
            
With flxarbeit(0)
    Call ChangeVerfallDatum(.TextMatrix(.row, 11))
End With

Call DefErrPop
End Sub

Sub OhneVerfallDatum()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("OhneVerfallDatum")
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

Call ChangeVerfallDatum

Call DefErrPop
End Sub

Sub InterneStreichung(pzn$)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("InterneStreichung")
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
Dim ch$

With flxarbeit(0)
    SQLStr$ = "SELECT * FROM Artikel WHERE PZN = " + pzn
    '    SQLStr = SQLStr + " AND LagerKz<>0"
    FabsErrf = Artikel.OpenRecordset(ArtikelRec, SQLStr)
    ArtikelRec.Close

    If (FabsErrf% = 0) Then
        If (ass.halt = "S") Then
            ch$ = " "
        Else
            ch$ = "S"
        End If
        ass.halt = ch$
        
        SQLStr = "UPDATE Artikel SET"
        SQLStr = SQLStr + " halt='" + SqlString(ass.halt) + "'"
        SQLStr = SQLStr + " WHERE Pzn=" + pzn
        Call Artikel.ActiveConn.Execute(SQLStr, lRecs&, adExecuteNoRecords)
        
        If (KontrollenTyp% = 0) Then
            .TextMatrix(.row, 16) = ch$
        End If
    End If
    
    If (.row < .Rows - 1) Then
        .row = .row + 1
    End If
    If (.row >= (.TopRow + opBereich.ArbeitAnzZeilen - 2)) Then
        .TopRow = .row - opBereich.ArbeitAnzZeilen + 2
    End If
    .col = 0
    .ColSel = .Cols - 1
    Call HighlightZeile
End With

Call DefErrPop
End Sub

Sub ChangeVerfallDatum(Optional nabl$ = "----")
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("ChangeVerfallDatum")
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
            
With flxarbeit(0)
    HALTBAR% = FileOpen("haltbar.dat", "RW")
    Seek #HALTBAR%, Val(.TextMatrix(.row, 17)) * Len(VerfallRec) + 1
    Get #HALTBAR%, , VerfallRec
    VerfallRec.nabl = nabl$
    Seek #HALTBAR%, Val(.TextMatrix(.row, 17)) * Len(VerfallRec) + 1
    Put #HALTBAR%, , VerfallRec
    Close #HALTBAR%

    .TextMatrix(.row, 15) = nabl$
    If (.row < .Rows - 1) Then
        .row = .row + 1
    End If
    If (.row >= (.TopRow + opBereich.ArbeitAnzZeilen - 2)) Then
        .TopRow = .row - opBereich.ArbeitAnzZeilen + 2
    End If
    Call HighlightZeile
End With

Call DefErrPop
End Sub

Sub HoleVerfallListe()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("HoleVerfallListe")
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
Dim i%, j%, drucken%, IntStreichungTyp%, VkLagerTyp%, NurVbm%, NurEigene%, NurKurzLäufer%
Dim AnzVerfall%
Dim NettoVk#, RohAufschlag#
Dim h$, Key$, AltKey$, pzn$, s$, vbm$

Call StartAnimation(Me, "Liste wird eingelesen ...")

If (KontrollenTyp% = 0) Then
    VerfallDatei$ = "haltbar.dat"
Else
    VerfallDatei$ = "haltbarv.dat"
End If

With flxarbeit(0)
    .Rows = 1
    .Redraw = False
End With

If (Dir(VerfallDatei$) <> "") Then
    HALTBAR% = FileOpen(VerfallDatei$, "R")
    
    Get #HALTBAR%, , VerfallFixStr$
    AnzVerfall% = CVI(VerfallFixStr$)
    
    h$ = Mid$(VerfallFixStr$, 3, 4)
    If (h$ = "0000") Then
        s$ = "Verfalldaten-Kontrolle bis "
    Else
        s$ = "Verfalldaten-Vorschau " + h$ + " - "
    End If
    Me.Caption = s$ + Mid$(VerfallFixStr$, 7, 4) + ", "
    
    For i% = 1 To AnzVerfall%
        If (EOF(HALTBAR%)) Then
            Exit For
        End If
        
        Get #HALTBAR%, , VerfallRec
        
        With VerfallRec
            h$ = .pzn
            h$ = h$ + vbTab + .srt + vbTab + .kurz + vbTab + .meng + vbTab + .meh
            h$ = h$ + vbTab + .vc + vbTab + .VerfallKz + vbTab + .KuLa
            
            s$ = Trim(.lldat)
            If (s$ <> "") Then
                s$ = Left$(s$, 2) + "." + Mid$(s$, 3, 2) + "." + Right$(s$, 2)
            End If
            h$ = h$ + vbTab + s$ + vbTab + Mid$(.Verfall1, 3) + vbTab + .Bestand1 + vbTab + Mid$(.Verfall2, 3) + vbTab + .Bestand2 + vbTab + .Lac + .Lac2
            
            h$ = h$ + vbTab
            
            SQLStr$ = "SELECT * FROM Artikel WHERE PZN = " + .pzn
            FabsErrf = Artikel.OpenRecordset(ArtikelRec, SQLStr)
            ArtikelRec.Close
            If (FabsErrf = 0) Then
                h$ = h$ + Format(ass.poslag, "0")
            End If
            
            h$ = h$ + vbTab + .nabl
            h$ = h$ + vbTab
            
            s$ = Trim(.Verfall1)
            If (s$ = "") Then
                s$ = Trim(.Verfall2)
            End If
            If (s$ = "") Then
                s$ = "000000"
            End If
            h$ = h$ + Right$(s$, 2) + Mid$(s$, 3, 2) + Left$(s$, 2) + .kurz
            h$ = h$ + vbTab + Format(i%, "0")
        End With
        
        flxarbeit(0).AddItem h$
    Next i%
    
    Close #HALTBAR%
End If

With flxarbeit(0)
    If (.Rows = 1) Then
        .AddItem vbTab + vbTab + "(leere Liste)"
    End If
    .FillStyle = flexFillRepeat
    .row = 1
    .col = 15
    .RowSel = .Rows - 1
    .ColSel = .col
    .CellBackColor = vbWhite
    .FillStyle = flexFillSingle
    If (KontrollenTyp% = 1) Then
        .ColWidth(2) = .ColWidth(2) + .ColWidth(15)
        .ColWidth(15) = 0
        .TextMatrix(0, 15) = ""
        .SelectionMode = flexSelectionByRow
        .col = 0
        .ColSel = .Cols - 1
    End If
End With

Call SortVerfallListe

Call StopAnimation(Me)

Call DefErrPop
End Sub

Sub SortVerfallListe()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("SortVerfallListe")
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

With flxarbeit(0)
    If (.Rows > 1) Then
        .Redraw = False
        
        .row = 1
        If (KontrollenSort% = 0) Then
            .col = 1
            .RowSel = .Rows - 1
            .ColSel = 4
        ElseIf (KontrollenSort% = 1) Then
            .col = 2
            .RowSel = .Rows - 1
            .ColSel = 4
        Else
            .col = 16
            .RowSel = .Rows - 1
            .ColSel = .col
        End If
        
        .Sort = 5
        .TopRow = 1
        .row = 1
        Call HighlightZeile
        If (KontrollenTyp% = 0) Then
            .col = 15
        Else
            .col = 0
            .ColSel = .Cols - 1
        End If
        .Redraw = True
    End If
End With

h$ = Me.Caption
ind% = InStr(h$, ",")
If (ind% > 0) Then
    h$ = Left$(h$, ind% + 1)
End If
h$ = h$ + KontrollenSortStr$(KontrollenSort%)
Me.Caption = h$

Call DefErrPop
End Sub

Sub UpdateVerfallListe()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("UpdateVerfallListe")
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
Dim i%, j%, drucken%, IntStreichungTyp%, VkLagerTyp%, NurVbm%, NurEigene%, NurKurzLäufer%
Dim AnzVerfall%, NeuAnzVerfall%, NeuVerfallDatum%, mm%, jj%, k&
Dim NettoVk#, RohAufschlag#
Dim h$, Key$, AltKey$, pzn$, s$, vbm$, nabl$

Call StartAnimation(Me, "Verfalldaten werden gespeichert ...")

HALTBAR% = FileOpen("haltbar.dat", "RW")

Get #HALTBAR%, , VerfallRec
AnzVerfall% = CVI(VerfallRec.pzn)
NeuAnzVerfall% = 0

For k& = 1 To AnzVerfall%
    If (EOF(HALTBAR%)) Then
        Exit For
    End If
    
    Seek #HALTBAR%, k& * Len(VerfallRec) + 1
    Get #HALTBAR%, , VerfallRec
    
    With VerfallRec
        nabl$ = Trim(.nabl)
        If (nabl$ = "") Then
            NeuAnzVerfall% = NeuAnzVerfall% + 1
            Seek #HALTBAR%, NeuAnzVerfall% * Len(VerfallRec) + 1
            Put #HALTBAR%, , VerfallRec
        ElseIf (nabl$ = "0000") Then
            SQLStr$ = "SELECT * FROM Artikel WHERE PZN = " + .pzn
            FabsErrf = Artikel.OpenRecordset(ArtikelRec, SQLStr)
            ArtikelRec.Close
            If (FabsErrf = 0) Then
                ass.halt = "S"
                ass.abl1 = iDate("010180")
                ass.abl2 = iDate("010180")

                SQLStr = "UPDATE Artikel SET"
                SQLStr = SQLStr + " halt='" + SqlString(ass.halt) + "'"
                        
'                h = sDate(ass.abl1)
'                If (h = "") Then
'                    h = "01.01.1900"
'                Else
'                    h = Left(h, 2) + "." + Mid(h, 3, 2) + "." + "20" + Right(h, 2)
'                End If
                h = OpDatum2String(ass.abl1)
                SQLStr = SQLStr + ", AblaufDatum1='" + h + "'"
                
'                h = sDate(ass.abl2)
'                If (h = "") Then
'                    h = "01.01.1900"
'                Else
'                    h = Left(h, 2) + "." + Mid(h, 3, 2) + "." + "20" + Right(h, 2)
'                End If
                h = OpDatum2String(ass.abl2)
                SQLStr = SQLStr + ", AblaufDatum2='" + h + "'"
                    
                SQLStr = SQLStr + " WHERE Pzn=" + .pzn
                Call Artikel.ActiveConn.Execute(SQLStr, lRecs&, adExecuteNoRecords)
            End If
        ElseIf (nabl$ = "----") Then
            'hat keinen Ablauf
            SQLStr$ = "SELECT * FROM Artikel WHERE PZN = " + .pzn
            FabsErrf = Artikel.OpenRecordset(ArtikelRec, SQLStr)
            ArtikelRec.Close
            If (FabsErrf = 0) Then
                ast.abl = "X"
                ass.abl1 = iDate("010180")
                ass.abl2 = iDate("010180")
                    
                SQLStr = "UPDATE Artikel SET"
                SQLStr = SQLStr + " Abl='" + SqlString(ast.abl) + "'"
                
'                h = sDate(ass.abl1)
'                If (h = "") Then
'                    h = "01.01.1900"
'                Else
'                    h = Left(h, 2) + "." + Mid(h, 3, 2) + "." + "20" + Right(h, 2)
'                End If
                h = OpDatum2String(ass.abl1)
                SQLStr = SQLStr + ", AblaufDatum1='" + h + "'"
                
'                h = sDate(ass.abl2)
'                If (h = "") Then
'                    h = "01.01.1900"
'                Else
'                    h = Left(h, 2) + "." + Mid(h, 3, 2) + "." + "20" + Right(h, 2)
'                End If
                h = OpDatum2String(ass.abl2)
                SQLStr = SQLStr + ", AblaufDatum2='" + h + "'"
                    
                SQLStr = SQLStr + " WHERE Pzn=" + .pzn
                Call Artikel.ActiveConn.Execute(SQLStr, lRecs&, adExecuteNoRecords)
            End If
        ElseIf (.KuLa = "A") Or (para.AblK = "A") Then
            'Langläufer nur entfernen oder belassen
            h$ = .nabl
            mm% = Val(Left$(h$, 2))
            jj% = Val(Right$(h$, 2))
            
            mm% = mm% + 1
            If (mm% > 12) Then
                mm% = 1
                jj% = jj% + 1
            End If
            h$ = "01" + Format(mm%, "00") + Format(jj%, "00")
            NeuVerfallDatum% = iDate(h$) - 1

           'speichern -----------------------------------------
            SQLStr$ = "SELECT * FROM Artikel WHERE PZN = " + .pzn
            FabsErrf = Artikel.OpenRecordset(ArtikelRec, SQLStr)
            ArtikelRec.Close
            If (FabsErrf = 0) Then
                ass.abl1 = NeuVerfallDatum%
                ass.abl2 = NeuVerfallDatum%
                    
                SQLStr = "UPDATE Artikel SET"
                
'                h = sDate(ass.abl1)
'                If (h = "") Then
'                    h = "01.01.1900"
'                Else
'                    h = Left(h, 2) + "." + Mid(h, 3, 2) + "." + "20" + Right(h, 2)
'                End If
                h = OpDatum2String(ass.abl1)
                SQLStr = SQLStr + " AblaufDatum1='" + h + "'"
                
'                h = sDate(ass.abl2)
'                If (h = "") Then
'                    h = "01.01.1900"
'                Else
'                    h = Left(h, 2) + "." + Mid(h, 3, 2) + "." + "20" + Right(h, 2)
'                End If
                h = OpDatum2String(ass.abl2)
                SQLStr = SQLStr + ", AblaufDatum2='" + h + "'"
                    
                SQLStr = SQLStr + " WHERE Pzn=" + .pzn
                Call Artikel.ActiveConn.Execute(SQLStr, lRecs&, adExecuteNoRecords)
            End If
        End If
    End With
Next k&

VerfallFixStr$ = MKI(NeuAnzVerfall%) + String(89, 0)
Put #HALTBAR%, 1, VerfallFixStr$

Close #HALTBAR%

Call StopAnimation(Me)

Call DefErrPop
End Sub

Sub AuslagernVerfallListeAlt()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("AuslagernVerfallListeAlt")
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
Dim ROWAHALT%, ok%, AnzVerfall%
Dim k&

Call StartAnimation(Me, "Auslagerungsliste wird erstellt ...")

HALTBAR% = FileOpen("haltbar.dat", "R")

Get #HALTBAR%, , VerfallRec
AnzVerfall% = CVI(VerfallRec.pzn)

ROWAHALT% = FileOpen("rowahalt.dat", "O")

For k& = 1 To AnzVerfall%
    If (EOF(HALTBAR%)) Then
        Exit For
    End If

'    Seek #HALTBAR%, k& * 82 + 1
    Get #HALTBAR%, , VerfallRec

    ok% = 0
    With VerfallRec
        If (Trim(.nabl) = "") Then
            ok% = True
        ElseIf (.KuLa <> "A") And (para.AblK <> "A") Then
            'Langläufer nur entfernen oder belassen
            ok% = True
        End If

        If (ok%) Then
           'speichern -----------------------------------------
            SQLStr$ = "SELECT * FROM Artikel WHERE PZN = " + .pzn
            '    SQLStr = SQLStr + " AND LagerKz<>0"
            FabsErrf = Artikel.OpenRecordset(ArtikelRec, SQLStr)
            ArtikelRec.Close
            If (FabsErrf = 0) Then
                Print #ROWAHALT%, .pzn + Format(ass.poslag, "0000")
            End If
        End If
    End With
Next k&

Close #ROWAHALT%
Close #HALTBAR%

Call StopAnimation(Me)

Call DefErrPop
End Sub

Function AuslagernVerfallListe%()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("AuslagernVerfallListe%")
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
Dim ROWAHALT%, ok%, AnzVerfall%
Dim k&
Dim s$, OpenChar$

'Call StartAnimation(Me, "Auslagerungsliste wird erstellt ...")

HALTBAR% = FileOpen("haltbar.dat", "R")

Get #HALTBAR%, , VerfallRec
AnzVerfall% = CVI(VerfallRec.pzn)

s = "VerfalldatenListe"
OpenChar$ = AuslagerungsListenName$(s$, "Ver")
If (OpenChar = "") Then
    AuslagernVerfallListe = 0
    Call DefErrPop: Exit Function
End If

Call StartAnimation(Me, "Auslagerungsliste wird erstellt ...")

ROWAHALT% = FileOpen(CurDir + "\rowa\" + s$ + ".Ver", OpenChar$)
'ROWAHALT% = FileOpen("rowahalt.dat", "O")

For k& = 1 To AnzVerfall%
    If (EOF(HALTBAR%)) Then
        Exit For
    End If

'    Seek #HALTBAR%, k& * 82 + 1
    Get #HALTBAR%, , VerfallRec

    ok% = 0
    With VerfallRec
        If (Trim(.nabl) = "") Then
            ok% = True
        ElseIf (.KuLa <> "A") And (para.AblK <> "A") Then
            'Langläufer nur entfernen oder belassen
            ok% = True
        End If

        If (ok%) Then
           'speichern -----------------------------------------
            SQLStr$ = "SELECT * FROM Artikel WHERE PZN = " + .pzn
            '    SQLStr = SQLStr + " AND LagerKz<>0"
            FabsErrf = Artikel.OpenRecordset(ArtikelRec, SQLStr)
            ArtikelRec.Close
            If (FabsErrf = 0) Then
                Print #ROWAHALT%, .pzn + Format(ass.poslag, "0000")
            End If
        End If
    End With
Next k&

Close #ROWAHALT%
Close #HALTBAR%

Call StopAnimation(Me)

AuslagernVerfallListe = True

Call DefErrPop
End Function

Sub HoleArtikelListe()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("HoleArtikelListe")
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
Dim i%, j%, l%, erg%
Dim h$, h2$, pzn$, s$

DruckAusDatei% = False

Call StartAnimation(Me, "Liste wird eingelesen ...")

With flxHidden
    .Rows = 1
    .FixedRows = 0
    .Rows = 0
    .Cols = 52
End With

MENGLIST% = FileOpen("menglist.dat", "I")

Do
    If (EOF(MENGLIST%)) Then
        Exit Do
    End If
    
    Line Input #MENGLIST%, s$
    pzn$ = Left$(s$, 8)
    
    h$ = HoleArtikelZeile$(pzn$)
    If (h$ <> "") Then
        With flxHidden
            .AddItem h$
            If (Len(h$) > l%) Then
                l% = Len(h$)
            End If
            
            If (.Rows > MaxArtikelListeSize%) Then
                h2$ = "Achtung!" + vbCrLf + vbCrLf + "Maximale Listengrösse von" + Str$(MaxArtikelListeSize%) + " erreicht! Einlesevorgang wird abgebrochen!"
                h2$ = h2$ + vbCrLf + "(Tip: mit F6-Drucken VOLLSTÄNDIGE Artikel-Liste!)"
                Call MessageBox(h2$, vbInformation)
                DruckAusDatei% = True
                Exit Do
            End If
        End With
    End If
Loop

Close #MENGLIST%

Call StopAnimation(Me)

Call ChangeArtikelListe

Call DefErrPop
End Sub

Sub HoleArtikelListeInDATEI()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("HoleArtikelListeInDATEI")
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
Dim i%, j%, l%, erg%, LIST_ID%, SORTPAR%, ind%
Dim AnzDS&
Dim h$, h2$, pzn$, s$, sTextMatrix$(5)

MENGLIST% = FileOpen("menglist.dat", "I")
LIST_ID% = FileOpen("menglxxx.dat", "O")

AnzDS& = 0
Do
    If (EOF(MENGLIST%)) Then
        Exit Do
    End If
    
    Line Input #MENGLIST%, s$
    pzn$ = Left$(s$, 8)
    
    h$ = HoleArtikelZeile$(pzn$)
    If (h$ <> "") Then
        h$ = h$ + vbTab
        h2$ = h$
        For i% = 0 To 5
            ind% = InStr(h2$, vbTab)
            If (ind% > 0) Then
                sTextMatrix$(i%) = Left$(h2$, ind% - 1)
                h2$ = Mid$(h2$, ind% + 1)
            End If
        Next i%
        If (KontrollenSort% = 0) Then
            h2$ = sTextMatrix$(2) + sTextMatrix$(3) + sTextMatrix$(4)
        ElseIf (KontrollenSort% = 1) Then
            h2$ = sTextMatrix$(0)
        Else
            h2$ = sTextMatrix$(5) + sTextMatrix$(2) + sTextMatrix$(3) + sTextMatrix$(4)
        End If
        h2$ = Left$(h2$ + Space$(50), 50) + vbTab
        h$ = Left$(h$ + Space$(200), 200)
        Print #LIST_ID%, h2$ + h$
        
        AnzDS& = AnzDS& + 1
    End If
Loop

Close #MENGLIST%
Close #LIST_ID%

SORTPAR% = FileOpen%("sort-par.dat", "O")
s$ = "menglxxx.dat/S"
Print #SORTPAR%, s$
s$ = "253"
Print #SORTPAR%, s$
s$ = "0"
Print #SORTPAR%, s$
s$ = Str$(AnzDS&)
Print #SORTPAR%, s$
s$ = "1,50"
Print #SORTPAR%, s$
Close #SORTPAR%
Call ExecDosJob("\user\dosrun.bat " + para.User + " sort-all.exe")

Call DefErrPop
End Sub

Function HoleArtikelZeile$(pzn$)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("HoleArtikelZeile$")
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
Dim i%, j%, l%, drucken%, erg%
Dim Termin&, jahr&
Dim fWert!, fMenge!, GesMenge!
Dim NettoVk#, RohAufschlag#
Dim h$, h2$, Key$, AltKey$, s$, vbm$, ret$
Dim ArtStat1 As clsArtStatistik

ret$ = ""

SQLStr$ = "SELECT * FROM Artikel WHERE PZN = " + PznString(Val(pzn$))   ' SqlPzn(pzn$)
SQLStr = SQLStr + " AND LagerKz<>0"
FabsErrf = Artikel.OpenRecordset(ArtikelRec, SQLStr)
drucken = (FabsErrf = 0)
ArtikelRec.Close
   
If (drucken%) Then
    RohAufschlag# = 0#
    If (ast.Aep > 0) Then
        NettoVk# = ast.avp / (100# + para.Mwst(Val(ast.mw))) * 100#
        RohAufschlag# = (NettoVk# - ast.Aep) * 100# / ast.Aep
    End If
    
    h$ = ast.pzn
    h$ = h$ + vbTab + vbTab + ast.KurzNeu + vbTab + ast.MengNeu + vbTab + ast.meh + vbTab + Format(Val(ast.wg), "0")
    
    h$ = h$ + vbTab
    If (ast.vc = "S") Then
        h$ = h$ + "S"
    End If
    h$ = h$ + vbTab + ast.rez
    h$ = h$ + vbTab
    If (ass.vbm > 0) Then
        h$ = h$ + Format(ass.vbm, "0")
    End If
    h$ = h$ + vbTab + Format(ass.bm, "0") + vbTab + Format(ass.mm, "0") + vbTab + sDate(ass.lld)
    h$ = h$ + vbTab + Format(ass.llm, "0") + vbTab + Left$(ast.kas, 1) + vbTab + Format(ass.Lief, "0")
    h$ = h$ + vbTab + Format(ass.poslag, "0")
    
    h2$ = ass.halt
    If (h2$ = Chr$(0)) Then
        h2$ = " "
    End If
    h$ = h$ + vbTab + h2$
    
    h$ = h$ + vbTab + sDate(ass.lld) + vbTab + Format(ass.llm, "0")
    h$ = h$ + vbTab + ast.herst + vbTab + ast.rez + ast.kas + ast.kasz
    
    'Kompl. Preise
    h$ = h$ + vbTab + Format(ast.Aep, "0.00") + vbTab + Format(ast.kp, "0.00") + vbTab + Format(ast.avp, "0.00")
    
    'Statistik
    Set ArtStat1 = New clsArtStatistik
    erg% = ArtStat1.StatistikRechnen(pzn$)
    
    For i% = 7 To 0 Step -1
        fWert! = 0
        If (erg%) Then
            fWert! = ArtStat1.MonatsWert(i% + 1)
        End If
        
        h$ = h$ + vbTab
        If (fWert! > 0) Then
            h$ = h$ + Str$(fWert!)
        End If
    Next i%
    
    h$ = h$ + vbTab + Format(ass.poslag, "0")
    
    'Lagerwert
    h$ = h$ + vbTab + Format(ast.Aep, "0.00") + vbTab + Format(ass.poslag, "0") + vbTab + Format(ast.Aep * ass.poslag, "0.00")
    
    'Rohaufschlag
'    h$ = h$ + vbTab + Format(ast.Aep, "0.00") + vbTab + Format(ast.avp, "0.00")
    
    'Umsatzliste
    h$ = h$ + vbTab + Format(ast.Aep, "0.00") + vbTab + Format(ast.avp, "0.00")
    Termin& = ArtStat1.Anfang - 1
    jahr& = (Termin& - 1) \ 12
    GesMenge! = 0
    For i% = 0 To 2
        h$ = h$ + vbTab
        If (i% < 2) Then
            fMenge! = ArtStat1.JahresWert(jahr& - 1 + i%)
        Else
            fMenge! = GesMenge!
        End If
        If (fMenge! <> 0!) Then
            h$ = h$ + Str$(fMenge!)
        End If
        
        h$ = h$ + vbTab
        fWert! = fMenge! * ast.Aep
        If (fWert! <> 0!) Then
            h$ = h$ + Format(fWert!, "0.00")
        End If
        
        h$ = h$ + vbTab
        fWert! = fMenge! * ast.avp
        If (fWert! <> 0!) Then
            h$ = h$ + Format(fWert!, "0.00")
        End If
        
        GesMenge! = GesMenge! + fMenge!
    Next i%
    
    Set ArtStat1 = Nothing
    
    ret = h$
End If

HoleArtikelZeile$ = ret$

Call DefErrPop
End Function

Sub ChangeArtikelListe()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("ChangeArtikelListe")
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
Dim i%, j%, ab%

With flxarbeit(0)
    .Redraw = False
    .Rows = 1
    
    opBereich.ArbeitWasDarunter = (KontrollenTyp% >= 3)
    flxSummen.Visible = (KontrollenTyp% >= 3)
    opBereich.RefreshBereich
    
    
    Call RefreshBereichsFlexSpalten
        
    For i% = 1 To flxHidden.Rows
        .AddItem " "
        For j% = 0 To 5
            .TextMatrix(i%, j%) = flxHidden.TextMatrix(i% - 1, j%)
        Next j%
        
        If (KontrollenTyp% = 0) Then
            ab% = 6
        ElseIf (KontrollenTyp% = 1) Then
            ab% = 21
        ElseIf (KontrollenTyp% = 2) Then
            ab% = 24
        ElseIf (KontrollenTyp% = 3) Then
            ab% = 33
        Else
            ab% = 36
        End If
        
        For j% = 6 To (.Cols - 3)
            .TextMatrix(i%, j%) = flxHidden.TextMatrix(i% - 1, ab% + (j% - 6))
        Next j%
    Next i%
    
    If (.Rows = 1) Then
        .AddItem vbTab + vbTab + "(leere Liste)"
    End If
    
    If (KontrollenTyp% = 3) Then
        Call SumArtikelListe
    ElseIf (KontrollenTyp% = 4) Then
        .FillStyle = flexFillRepeat

        .col = 8
        .row = .FixedRows
        .ColSel = .col + 2
        .RowSel = .Rows - 1
        .CellBackColor = RGB(190, 190, 190)
    
        .col = 11
        .row = .FixedRows
        .ColSel = .col + 2
        .RowSel = .Rows - 1
        .CellBackColor = wpara.FarbeDunklerBereich
    
        .col = 14
        .row = .FixedRows
        .ColSel = .col + 2
        .RowSel = .Rows - 1
        .CellBackColor = RGB(190, 190, 190)
        .FillStyle = flexFillSingle
        
        Call SumArtikelListe
    End If
    
    .row = 1
    .col = 0
    .ColSel = .Cols - 1
    
    Call SortArtikelListe
    
    .Redraw = True
End With
    
Font.Bold = False

Call DefErrPop
End Sub

Sub SumArtikelListe()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("SumArtikelListe")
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
Dim i%, j%, ind%, anz%
Dim sum#
Dim h$

With flxarbeit(0)
    anz% = 0
    For i% = 1 To (.Rows - 1)
        If (.TextMatrix(i%, 0) <> "") Then
            anz% = anz% + 1
        End If
    Next i%
    flxSummen.TextMatrix(0, 0) = Format(anz%, "0") + " Artikel"
    
    If (KontrollenTyp% = 3) Then
        For j% = 7 To 8
            sum# = 0
            For i% = 1 To (.Rows - 1)
                sum# = sum# + xVal(.TextMatrix(i%, j%))
            Next i%
            If (j% = 7) Then
                flxSummen.TextMatrix(0, j% - 6) = Format(sum#, "0")
            Else
                flxSummen.TextMatrix(0, j% - 6) = Format(sum#, "0.00")
            End If
        Next j%
    Else
        For j% = 8 To 16
            sum# = 0
            For i% = 1 To (.Rows - 1)
                sum# = sum# + xVal(.TextMatrix(i%, j%))
            Next i%
            If (j% Mod 3 = 2) Then
                flxSummen.TextMatrix(0, j% - 7) = Format(sum#, "0")
            Else
                flxSummen.TextMatrix(0, j% - 7) = Format(sum#, "0.00")
            End If
        Next j%
    End If
    
End With

Call DefErrPop
End Sub

Sub SortArtikelListe()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("SortArtikelListe")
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
Dim h$

With flxarbeit(0)
    .Redraw = False
    
    For i% = 1 To (.Rows - 1)
        If (KontrollenSort% = 0) Then
            h$ = .TextMatrix(i%, 2) + .TextMatrix(i%, 3) + .TextMatrix(i%, 4)
        ElseIf (KontrollenSort% = 1) Then
            h$ = .TextMatrix(i%, 0)
        Else
            h$ = .TextMatrix(i%, 5) + .TextMatrix(i%, 2) + .TextMatrix(i%, 3) + .TextMatrix(i%, 4)
        End If
        .TextMatrix(i%, .Cols - 2) = h$
    Next i%
    
    .row = 1
    .col = .Cols - 2
    .RowSel = .Rows - 1
    .ColSel = .col
    .Sort = 5
    
    .TopRow = 1
    .row = 1
    Call HighlightZeile
    .col = 0
    .ColSel = .Cols - 1
    
    .Redraw = True
End With

h$ = "Artikel-Liste  " + AktListenName$ + "  "
h$ = h$ + KontrollenTypStr$(KontrollenTyp%) + ", "
h$ = h$ + KontrollenSortStr$(KontrollenSort%)
Me.Caption = h$
    
Call DefErrPop
End Sub

Sub AuslagernArtikelListeAlt()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("AuslagernArtikelListeAlt")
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
Dim ROWALIST%
Dim pzn$, s$, OpenChar$

If (MessageBox("Neue Auslagerungsliste erstellen?" + vbCrLf + "(bei Antwort Nein wird eine bestehende Auslagerungsliste ergänzt)", vbQuestion Or vbYesNo Or vbDefaultButton1) = vbYes) Then
    OpenChar$ = "O"
Else
    OpenChar$ = "A"
End If

Call StartAnimation(Me, "Auslagerungsliste wird erstellt ...")

MENGLIST% = FileOpen("menglist.dat", "I")
ROWALIST% = FileOpen("rowalist.dat", OpenChar$)

Do
    If (EOF(MENGLIST%)) Then
        Exit Do
    End If

    Line Input #MENGLIST%, s$
    pzn$ = Left$(s$, 8)
    Print #ROWALIST%, pzn$ + Format(1, "0000")
Loop

Close #ROWALIST%
Close #MENGLIST%

Call StopAnimation(Me)

Call DefErrPop
End Sub

Function AuslagernArtikelListe%()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("AuslagernArtikelListe%")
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
Dim ROWALIST%, ret%
Dim pzn$, s$, s2$, OpenChar$

s = "ArtikelListe"
OpenChar$ = AuslagerungsListenName$(s$, "Art")
If (OpenChar = "") Then
    AuslagernArtikelListe = 0
    Call DefErrPop: Exit Function
End If

Call StartAnimation(Me, "Auslagerungsliste wird erstellt ...")

MENGLIST% = FileOpen("menglist.dat", "I")
ROWALIST% = FileOpen(CurDir + "\rowa\" + s$ + ".ART", OpenChar$)

Do
    If (EOF(MENGLIST%)) Then
        Exit Do
    End If

    Line Input #MENGLIST%, s$
    pzn$ = Left$(s$, 8)
    Print #ROWALIST%, pzn$ + Format(1, "0000")
Loop

Close #ROWALIST%
Close #MENGLIST%

Call StopAnimation(Me)

AuslagernArtikelListe = True

Call DefErrPop
End Function

Function AuslagerungsListenName$(sName$, sTyp$)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("AuslagerungsListenName$")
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
Dim ret%
Dim s$, s2$, OpenChar$

Do
    s$ = Trim(MyInputBox("Name der Auslagerungs-Liste:", "Auslagerungs-Liste", sName))
    If (s$ = "") Then
        AuslagerungsListenName = ""
        Call DefErrPop: Exit Function
    End If

    ret = vbYes
    If (Dir(CurDir + "\rowa\" + s$ + "." + sTyp) <> "") Then
        s2 = "Auslagerungs-Liste '" + s$ + "' bereits vorhanden! Überschreiben ?"
        s2 = s2 + vbCrLf + vbCrLf
        s2 = s2 + "JA" + vbTab + "Liste wird überschrieben" + vbCrLf
        s2 = s2 + "NEIN" + vbTab + "Liste wird ergänzt" + vbCrLf
        s2 = s2 + "ABBR" + vbTab + "zurück zur Namenseingabe" + vbCrLf
        ret% = MessageBox(s2, vbYesNoCancel Or vbDefaultButton2 Or vbQuestion)
    End If

    If (ret = vbYes) Then
        OpenChar$ = "O"
        Exit Do
    ElseIf (ret = vbNo) Then
        OpenChar$ = "A"
        Exit Do
    End If
Loop

sName = s$
AuslagerungsListenName = OpenChar

Call DefErrPop
End Function

Sub mnuBearbeitenZusatz_Click(index As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("mnuBearbeitenZusatz_Click")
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
Dim i%, erg%, Max%, LetztArtikelListe%
Dim pzn$, h$

Select Case index
    Case 0
End Select

Call DefErrPop
End Sub

Private Sub flxarbeit_KeyPress(index As Integer, KeyAscii As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("flxArbeit_KeyPress")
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

If (index = 0) Then
    If (KeyAscii = vbKeySpace) Then
'        Call ToggleAbgleichZeile
'        Call NaechsteAbgleichZeile
    ElseIf (InStr("ABCDEFGHIJKLMNOPQRSTUVWXYZ", UCase(Chr$(KeyAscii))) > 0) Then
        Call SelectZeile(UCase(Chr$(KeyAscii)))
    End If
End If

Call DefErrPop
End Sub

Sub NaechsteAbgleichZeile()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("NaechsteAbgleichZeile")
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

With flxarbeit(0)
    If (.row < .Rows - 1) Then
        .row = .row + 1
        If (.TopRow + opBereich.ArbeitAnzZeilen - 1 <= .row) Then
            .TopRow = .row
        End If
    End If
End With

Call DefErrPop
End Sub

Sub LoescheAbgleichZeile()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("LoescheAbgleichZeile")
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
'Dim rInd%, Geloescht%
'Dim pzn$, ch$
'
'rInd% = SucheFlexZeile%(True)
'If (rInd% > 0) Then
'
'    Geloescht% = abgl.loesch
'    If (Geloescht%) Then
'        abgl.loesch = 0
'    Else
'        abgl.loesch = 1
'    End If
'
'    abgl.PutRecord (rInd% + 1)
'    Call ZeigeAbgleichZeile(rInd%)
'    Call ErhoeheAbgleichCounter
'End If

Call DefErrPop
End Sub

Sub HighlightZeile(Optional NurNormalMachen% = False)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("HighlightZeile")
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
Dim aRow%, aCol%, rInd%
Dim RkLaufNr&, lColor&
Dim h$, KalkText$, DirektWerte$
Static aRkLaufNr&, aFlexRow%

KeinRowColChange% = True
Call opBereich.HighlightZeile(NurNormalMachen)
'With flxarbeit(0)
'    If (NurNormalMachen%) Then
'        .HighLight = flexHighlightNever
'
'        aRow% = .row
'        aCol% = .col
'
'        If (aFlexRow% < .Rows) Then
'            .FillStyle = flexFillRepeat
'            .row = aFlexRow%
'
'            If (para.Newline) Then
'                .col = 0
'                lColor = .CellBackColor
'                .col = 2
'                .ColSel = .Cols - 1
'                .CellBackColor = lColor 'vbWhite
'            Else
'                .col = 0
'                .ColSel = .Cols - 1
'                .CellForeColor = .ForeColor
'            End If
'            .FillStyle = flexFillSingle
'            .col = aCol%
'        End If
'
'        aRkLaufNr& = -1&
'        aFlexRow% = .row
'        .HighLight = flexHighlightWithFocus
'        KeinRowColChange% = False
'    Else
'        RkLaufNr& = Val(.TextMatrix(.row, 0))
'        If (RkLaufNr& <> aRkLaufNr&) Or (aFlexRow% <> .row) Then
'
'            .HighLight = flexHighlightNever
'            KeinRowColChange% = True
'
'            aRow% = .row
'            aCol% = .col
'
'            .FillStyle = flexFillRepeat
'
'            If (aFlexRow% < .Rows) Then
'                .row = aFlexRow%
'                If (para.Newline) Then
'                    .col = 0
'                    lColor = .CellBackColor
'                    .col = 2
'                    .ColSel = .Cols - 1
'                    .CellBackColor = lColor 'vbWhite
'                Else
'                    .col = 0
'                    .ColSel = .Cols - 1
'                    .CellForeColor = .ForeColor
'                End If
'                .row = aRow%
'            End If
'
'            If (para.Newline) Then
'                .col = 2
'                .ColSel = .Cols - 1
'                .CellBackColor = RGB(232, 217, 172)
'            Else
'                .col = 0
'                .ColSel = .Cols - 1
'                .CellForeColor = wpara.FarbeAktZeile
'            End If
'
'            .FillStyle = flexFillSingle
'            .col = aCol%
'
'            Call FormKurzInfo
'            aRkLaufNr& = RkLaufNr&
'            aFlexRow% = .row
'            .HighLight = flexHighlightWithFocus
'        End If
'
'    End If
'End With
KeinRowColChange% = False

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

Call opToolbar.SpeicherIniToolbar
Set opToolbar = Nothing
Set InfoMain = Nothing

Call DefErrPop
End Sub

Function KorrPzn$(Optional iPzn$ = "")
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("KorrPzn$")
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
Dim ch$

If (iPzn$ = "") Then
    With flxarbeit(0)
        iPzn$ = .TextMatrix(.row, 0)
    End With
End If

ch$ = Left$(iPzn$, 1)
If (Asc(ch$) > 127) Then
    ch$ = Chr$(Asc(ch$) - 128)
    Mid$(iPzn$, 1, 1) = ch$
End If

KorrPzn$ = iPzn$

Call DefErrPop
End Function

Function KorrTxt$()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("KorrTxt$")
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
Dim h$

With flxarbeit(0)
    h$ = Trim(.TextMatrix(.row, 2)) + "  " + Trim(.TextMatrix(.row, 3)) + .TextMatrix(.row, 4)
End With

KorrTxt$ = h$

Call DefErrPop
End Function

Public Sub ZeigeWerte(Optional AnzeigeFlag% = True)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("ZeigeWerte")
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
'Dim i%, j%, AnzRows%, ind%, r%, redraw%, OldRow%, oldCol%, oldStatus%, erg%, iiLief%, iaLief%
'Dim MarkZeilen%, MarkPackungen%, AnzBestellWerteCols%, IstBewertungOk%
'Dim preis#, ZeilenWert#
'Dim sp&, sp2&, x1&, x2&, y1&, Y2&, TextH&, TextW&, NachLinks&, lColor&
'Dim tx$, BestellWerte$(2), BestellWerteText$(2)
'
'Dim MarkWert#, GesamtWert#
'
'MarkWert# = 0#
'GesamtWert# = 0#
'
'MarkZeilen% = 0
'MarkPackungen% = 0
'
'AnzBestellWerteCols% = 3
'
'If (AbgleichAnzeige% > 0) Then
'    With flxarbeit(0)
'        OldRow% = .row
'        oldCol% = .col
'        oldStatus% = .redraw
'        .redraw = False
'        AnzRows% = .Rows - 1
'        For i% = 1 To AnzRows%
'            tx$ = .TextMatrix(i%, 9)   'EK
'            If (tx$ <> "") Then
'                If (Trim(.TextMatrix(i%, 1)) <> "") Then
'                    .row = i%
'                    .col = 1
'                    sp& = .CellBackColor
'                    If (sp& = vbButtonFace) Then 'richtiger Lief
'
'                        MarkZeilen% = MarkZeilen% + 1
'                        MarkPackungen% = MarkPackungen% + Val(.TextMatrix(i%, 5))
'
'                        preis# = CDbl(.TextMatrix(i%, 9))
'                        ZeilenWert# = preis# * Val(.TextMatrix(i%, 5))  'RetMenge
'                        MarkWert# = MarkWert# + ZeilenWert#
'
'                        GesamtWert# = GesamtWert# + ZeilenWert#
'
'                    End If
'                End If
'            End If
'        Next i%
'        .row = OldRow%
'        .col = oldCol%
'        .redraw = oldStatus%
'    End With
'
'    picBestellWerte.Visible = True
'Else
'    picBestellWerte.Visible = False
'End If
'
'
'If (AnzeigeFlag%) Then
'    With picBestellWerte
'        .Font = flxarbeit(0).Font
'        .Cls
'
'        sp& = .Width / AnzBestellWerteCols%
'        x1& = sp&
'        For i% = 1 To AnzBestellWerteCols%
'            picBestellWerte.Line (x1&, 0)-(x1&, .ScaleHeight), vbBlack
'            x1& = x1& + sp&
'        Next i%
'
'        TextH& = .TextHeight("Äg")
'        TextW& = .TextWidth("999999.99") + 2 * Screen.TwipsPerPixelX
'
'
'        BestellWerteText$(0) = "Zeilen"
'        BestellWerteText$(1) = "Packungen"
'        BestellWerteText$(2) = "Wert"
'
'        If (AbgleichAnzeige% > 0) Then
'            BestellWerte$(0) = Format(MarkZeilen%, "0")
'            BestellWerte$(1) = Format(MarkPackungen%, "0")
'            BestellWerte$(2) = Format(MarkWert#, "0.00")
'        Else
'            For i% = 0 To 2
'                BestellWerte$(i%) = ""
'            Next i%
'        End If
'
'        sp& = .Width / AnzBestellWerteCols%
'        x1& = sp& - TextW& - 4 * Screen.TwipsPerPixelX
'        x2& = sp& - 2 * Screen.TwipsPerPixelX
'
'        For i% = 1 To AnzBestellWerteCols%
'            Y2& = picBestellWerte.ScaleHeight - 15
'
'            tx$ = BestellWerteText$(i% - 1)
'            NachLinks& = .TextWidth(tx$)
'            .CurrentX = x1& - 2 * Screen.TwipsPerPixelX - NachLinks&
'            .CurrentY = 0
'            picBestellWerte.Print tx$
'
'            lColor& = vbWhite
'            picBestellWerte.Line (x1&, 0)-(x2&, Y2&), lColor&, BF
'            picBestellWerte.Line (x1&, 0)-(x2&, Y2&), vbBlack, B
'
'            .CurrentX = x1& + 4 * Screen.TwipsPerPixelX
'            .CurrentY = 0
'            lColor& = .ForeColor
'            picBestellWerte.Print BestellWerte$(i% - 1)
'            .ForeColor = lColor&
'
'            x1& = x1& + sp&
'            x2& = x2& + sp&
'        Next i%
'    End With
'End If
        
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

Sub SpeicherVerfallListe()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("SpeicherVerfallListe")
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
Dim j%, drucken%, IntStreichungTyp%, VkLagerTyp%, NurVbm%, NurEigene%, NurKurzLäufer%
Dim AnzVerfall%, heute%, ok%, LeerAbl%, ActMenge%, vBestand%(1)
Dim AbInt%, AbInt1%, AbInt2%, LlInt%, xAbl%
Dim i&, lAnz&
Dim AbStr$, AbStr1$, AbStr2$, LlStr$, VerfallAbStr$, VerfallBisStr$
Dim NettoVk#, RohAufschlag#
Dim h$, Key$, AltKey$, pzn$, s$, s1$, vbm$, KuLa$, jj$

Dim Prozent!, StartZeit!, Dauer!, GesamtDauer!, RestDauer!
Dim sRec As New ADODB.Recordset

'Call StartAnimation(Me, "Liste wird erstellt ...")

If (KontrollenTyp% = 0) Then
    VerfallDatei$ = "haltbar.dat"
Else
    VerfallDatei$ = "haltbarv.dat"
End If

On Error Resume Next
Kill VerfallDatei$
On Error GoTo DefErr

h$ = Format(Now, "DDMMYY")
heute% = iDate(h$)
    
HALTBAR% = FileOpen(VerfallDatei$, "RW")
VerfallFixStr$ = String(91, 0)
Put #HALTBAR%, 1, VerfallFixStr$

AnzVerfall% = 0

lAnz = 0
SQLStr = "SELECT COUNT(*) AS Anz FROM Artikel WHERE LagerKz<>0"
sRec.Open SQLStr, Artikel.ActiveConn
If (sRec.RecordCount <> 0) Then
    lAnz& = sRec!anz
End If
sRec.Close

SQLStr$ = "SELECT * FROM Artikel WHERE LagerKz<>0"
SQLStr = SQLStr + " ORDER BY SortierName"
On Error Resume Next
ArtikelRec.Close
Err.Clear
On Error GoTo DefErr
ArtikelRec.Open SQLStr, Artikel.ActiveConn
    
frmFortschritt!prgBestVors.Max = lAnz
StartZeit! = Timer
'AnzGef% = 0

LeerAbl% = iDate("010180")

i = 0
Do
    If (ArtikelRec.EOF) Then
        Exit Do
    End If
        
    Call Artikel.DB2DOS(ArtikelRec)
    

    pzn$ = ass.pzn
    
'    If (pzn$ = "01343682") Then
'        Beep
'    End If
    
    ok% = True
    If (Val(ass.pzn) = 0) Or (Val(ass.pzn) = 9999999) Then
        ok% = 0
    End If
    If (VerfallStreichung% = 0) And (ass.halt = "S") Then
        ok% = 0
    End If

    If (ass.abl1 = LeerAbl%) And (ass.abl2 = LeerAbl%) Then
        ok% = 0
    End If
    
    If (VerfallDbOk) Then
        AbInt1% = 0
        AbInt2% = 0
        vBestand(0) = 0
        vBestand(1) = 0
        
        SQLStr$ = "SELECT * FROM VerfallDaten WHERE Pzn=" + pzn
        SQLStr$ = SQLStr$ + " AND (Menge>0)"
        SQLStr$ = SQLStr$ + " ORDER BY Verfall"
        Set VerfallRec2 = VerfallDB.OpenRecordset(SQLStr$)
        For j = 1 To 2
            If (VerfallRec2.EOF) Then
                Exit For
            End If
            
            ActMenge = CheckNullInt(VerfallRec2!menge)
            If (ActMenge > 0) Then
                vBestand(j - 1) = ActMenge
                If (Year(VerfallRec2!Verfall) >= 2050) Then
                    xAbl = 0
                Else
                    h = Format(VerfallRec2!Verfall, "DDMMYY")
                    xAbl = iDate(h)
                End If
                If (j = 1) Then
                    AbInt1 = xAbl
                Else
                    AbInt2 = xAbl
                End If
            End If
            
            VerfallRec2.MoveNext
        Next j
    Else
        AbInt1% = ass.abl1
        If (AbInt1% = LeerAbl%) Then
            AbInt1% = 0
        End If
        
        AbInt2% = ass.abl2
        If (AbInt2% = LeerAbl%) Then
            AbInt2% = 0
        End If
    End If
    AbStr1$ = sDate(AbInt1%)
    AbStr2$ = sDate(AbInt2%)
    
    LlInt% = ass.lld
    LlStr$ = sDate(LlInt%)
    
    'nur Kurzläufer
    'kein Ablauf vorhanden ?
    If (VerfallTyp% = 1) And (AbStr1$ = "") And (AbStr2$ = "") Then
        ok% = 0
    End If
    If (VerfallTyp% = 2) And ((AbStr1$ <> "") Or (AbStr2$ <> "")) Then
        ok% = 0
    End If
    
'    FabsErrf% = ast.IndexSearch(0, pzn$, FabsRecno&)
'    If (FabsErrf% = 0) Then
'        ast.GetRecord (FabsRecno& + 1)
'    Else
'        ok% = 0
'    End If
    If (Left$(ast.abl, 1) = "X") Then
        ok% = 0
    End If
    If (PosArtikel%) Then
        If (ass.poslag <= 0) Then
            ok% = 0
        End If
    End If
    
    If (ok%) Then
        'alles außer Rowa
        If (VerfallLager% = 1) And ((ast.Lac = RowaLac$) Or (ast.Lac = RowaLacKuehl$)) Then
            ok% = 0
        End If
        'nur Rowa-Artikel
        If (VerfallLager% = 2) And (ast.Lac <> RowaLac$) And (ast.Lac <> RowaLacKuehl$) Then
            ok% = 0
        End If
    End If
    
    If (AbStr1$ = "") And (AbStr2$ = "") Then
        KuLa$ = "L"
    Else
        KuLa$ = "A"
    End If
    
    If (LlStr$ = "") Then
        LlStr$ = "000000"
        LlInt% = 0
    End If
    
    If (KuLa$ = "L") Then
        AbInt1% = OpDateAdd%("Y", 1, LlInt%)
        AbStr1$ = sDate(AbInt1%)
        AbInt2% = AbInt1%
        AbStr2$ = AbStr1$
    End If
    
    'aussuchen des kürzeren Ablaufdatums
    AbStr$ = String$(6, "0")
    If (AbInt1% = 0) Then
        AbInt% = AbInt2%
    ElseIf (AbInt2% = 0) Then
        AbInt% = AbInt1%
    ElseIf (AbInt1% < AbInt2%) Then
        AbInt% = AbInt1%
        AbStr$ = AbStr1$
    Else
        AbInt% = AbInt2%
        AbStr$ = AbStr2$
    End If

    'abgelaufen ????
    If (KontrollenTyp% = 0) Then
        If (AbInt% > VerfallBis%) Then
            ok% = 0
        End If
        If (AbInt% <= heute%) Then
            AbStr$ = "0000"
        End If
    Else
        If (AbInt1% >= VerfallAb%) Then
            If (AbInt1% > VerfallBis%) Then
                ok% = 0
            End If
        ElseIf (AbInt2% >= VerfallAb%) Then
            If (AbInt2% > VerfallBis%) Then
                ok% = 0
            End If
        Else
            ok% = 0
        End If
    End If
        '
        
    If (ok%) Then
        s$ = " "
        If (ast.vc = "S") Then
            s$ = "S"
        End If
        
        s1$ = ass.halt
        If (s1$ = Chr$(0)) Then
            s1$ = " "
        End If
        
        If (KuLa$ = "L") Then
            AbStr$ = "000000"
            AbStr1$ = AbStr$
            AbStr2$ = AbStr$
        End If
        
        If (AbStr1$ = "") Or (AbStr1$ = "010180") Or (AbStr1$ = "000000") Then
            AbStr1$ = Space$(6)
        End If
        If (AbStr2$ = "") Or (AbStr2$ = "010180") Or (AbStr2$ = "000000") Then
            AbStr2$ = Space$(6)
        End If
        If (LlStr$ = "") Or (LlStr$ = "010180") Or (LlStr$ = "000000") Then
            LlStr$ = Space$(6)
        End If
        
        With VerfallRec
            .pzn = ast.pzn
            .kurz = ast.kurz
            .meng = ast.meng
            .meh = ast.meh
            .vc = s$
            .VerfallKz = s1$
            .KuLa = KuLa$
            .lldat = LlStr$
            .Verfall1 = AbStr1$
            .Verfall2 = AbStr2$
            .Lac = ast.Lac
            .Lac2 = ass.Lac2
            
            If (VerfallDbOk) Then
                .Bestand1 = CStr(vBestand(0))
                .Bestand2 = CStr(vBestand(1))
            Else
                .Bestand1 = " "
                .Bestand2 = " "
            End If
            
            jj$ = "00"
            If (Val(AbStr$) > 0) Then
                jj$ = "19"
                If (Val(Right$(AbStr$, 2)) < 50) Then
                    jj$ = "20"
                End If
            End If
            .srt = KuLa$ + jj$ + Right$(AbStr$, 2) + Mid$(AbStr$, 3, 2)
            .nabl = Space$(4)
            
            .Leer1 = Space$(1)
            .Leer2 = Space$(1)
            .Leer3 = Space$(1)
            .Leer4 = Space$(1)
            .Leer5 = Space$(1)
            .Leer6 = Space$(1)
        End With
        
        AnzVerfall% = AnzVerfall% + 1
        Put #HALTBAR%, , VerfallRec
    End If
    
    If (i Mod 100 = 0) Then
        frmFortschritt!lblBestVorsStatusWert(0).Caption = i
        frmFortschritt!lblBestVorsStatusWert(1).Caption = AnzVerfall%
        Dauer! = Timer - StartZeit!
        frmFortschritt!lblBestVorsDauerWert(0).Caption = Format$(Dauer! \ 60, "##0") + ":" + Format$(Dauer! Mod 60, "00")
        Prozent! = (i / lAnz) * 100!
        If (Prozent! > 0) Then
            GesamtDauer! = (Dauer! / Prozent!) * 100!
        Else
            GesamtDauer! = Dauer!
        End If
        RestDauer! = GesamtDauer! - Dauer!
        frmFortschritt!lblBestVorsDauerWert(1).Caption = Format$(RestDauer! \ 60, "##0") + ":" + Format$(RestDauer! Mod 60, "00")
        frmFortschritt!prgBestVors.Value = i
        frmFortschritt!lblBestVorsProzent.Caption = Format$(Prozent!, "##0") + " %"
        
        h$ = Format$(Prozent!, "##0") + " %"
        With frmFortschritt!picBestVorsProgress
            .Cls
            .CurrentX = (.ScaleWidth - .TextWidth(h$)) \ 2
            .CurrentY = (.ScaleHeight - .TextHeight(h$)) \ 2
            frmFortschritt!picBestVorsProgress.Print h$
            frmFortschritt!picBestVorsProgress.Line (0, 0)-((Prozent! * .ScaleWidth) \ 100, .ScaleHeight), vbHighlight, BF
'                Call BitBlt(.hdc, 0, 0, .ScaleWidth, .ScaleHeight, .hdc, 0, 0, &HCC0020)
        End With
        
        DoEvents
        If (FortschrittAbbruch% = True) Then
            Exit Do
        End If
    End If
    
    i = i + 1
    ArtikelRec.MoveNext
Loop

VerfallAbStr$ = "0000"
VerfallBisStr$ = "0000"
If (VerfallAb% > 0) Then
    VerfallAbStr$ = Mid$(sDate(VerfallAb%), 3)
End If
If (VerfallBis% > 0) Then
    VerfallBisStr$ = Mid$(sDate(VerfallBis%), 3)
End If
VerfallFixStr$ = MKI(AnzVerfall%) + VerfallAbStr$ + VerfallBisStr$ + String(81, 0)
Put #HALTBAR%, 1, VerfallFixStr$

Close #HALTBAR%

Call StopAnimation(Me)

Call DefErrPop
End Sub

Sub SpeicherArtikelListe()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("SpeicherArtikelListe")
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
Dim j%, drucken%, IntStreichungTyp%, VkLagerTyp%, NurVbm%, NurEigene%, NurKurzLäufer%, NurOhneLief%, NurFest%, NurFestAvp%
Dim AnzVerfall%, heute%, ok%, AnzGef%
Dim AbInt%, AbInt1%, AbInt2%, LlInt%
Dim i&, lAnz&
Dim AbStr$, AbStr1$, AbStr2$, LlStr$, VerfallAbStr$, VerfallBisStr$
Dim NettoVk#, RohAufschlag#
Dim h$, Key$, AltKey$, pzn$, s$, s1$, vbm$, KuLa$, jj$

Dim Prozent!, StartZeit!, Dauer!, GesamtDauer!, RestDauer!
Dim sRec As New ADODB.Recordset


'Call StartAnimation(frmListArt, "Liste wird erstellt ...")

VerfallDatei$ = "menglist.dat"

On Error Resume Next
Kill VerfallDatei$
On Error GoTo DefErr

MENGLIST% = FileOpen(VerfallDatei$, "RW")

Call InitPatternTest

With frmListArt
    IntStreichungTyp% = .cboEinschränkung(0).ListIndex
    VkLagerTyp% = .cboEinschränkung(1).ListIndex
    NurOhneLief% = .chkEinschränkung(0).Value
    NurVbm% = .chkEinschränkung(1).Value
    NurEigene% = .chkEinschränkung(2).Value
    NurKurzLäufer% = .chkEinschränkung(3).Value
    NurFest% = .chkEinschränkung(4).Value
    NurFestAvp% = .chkEinschränkung(5).Value
End With

lAnz = 0
SQLStr = "SELECT COUNT(*) AS Anz FROM Artikel WHERE LagerKz<>0"
sRec.Open SQLStr, Artikel.ActiveConn
If (sRec.RecordCount <> 0) Then
    lAnz& = sRec!anz
End If
sRec.Close

SQLStr$ = "SELECT * FROM Artikel WHERE LagerKz<>0"
SQLStr = SQLStr + " ORDER BY SortierName"
On Error Resume Next
ArtikelRec.Close
Err.Clear
On Error GoTo DefErr
ArtikelRec.Open SQLStr, Artikel.ActiveConn
    
frmFortschritt!prgBestVors.Max = lAnz
StartZeit! = Timer
AnzGef% = 0

i = 0
Do
    If (ArtikelRec.EOF) Then
        Exit Do
    End If
        
    Call Artikel.DB2DOS(ArtikelRec)
    
    pzn$ = ass.pzn
    
    drucken% = True
    
    If (drucken%) Then
        If (IntStreichungTyp% = 1) And (ass.halt <> "S") Then
            drucken% = 0
        End If
        If (IntStreichungTyp% = 2) And (ass.halt = "S") Then
            drucken% = 0
        End If
        If (VkLagerTyp% = 1) And (ass.tplatz = 0) Then
            drucken% = 0
        End If
        If (VkLagerTyp% = 2) And (ass.tplatz <> 0) Then
            drucken% = 0
        End If
        If (NurOhneLief%) And (ass.Lief > 0) Then
            drucken% = 0
        End If
        If (NurVbm%) And (ass.vbm = 0) Then
            drucken% = 0
        End If
        If (NurKurzLäufer%) And (Left$(ast.abl, 1) <> "A") Then
            drucken% = 0
        End If
        If (para.Land = "D") Then
            If (NurFest%) And (ast.kp < 0.01) Then
                drucken% = 0
            End If
            If (NurFestAvp%) And (ast.kp >= ast.avp) Then
                drucken% = 0
            End If
        End If
    End If
    
    If (drucken%) Then
        If (NurEigene%) Then
            SQLStr$ = "SELECT * FROM TAXE WHERE PZN = " + SqlPzn(ast.pzn)
            'Set TaxeRec = TaxeDB.OpenRecordset(SQLStr$)
            On Error Resume Next
            TaxeRec.Close
            Err.Clear
            On Error GoTo DefErr
            TaxeRec.Open SQLStr, taxeAdoDB.ActiveConn
            If (TaxeRec.EOF = False) Then
                drucken% = 0
            End If
        End If
    End If
    
    If (drucken%) Then
        drucken% = CheckListArt%
    End If
    
    If (drucken%) Then
        With ListArtRec
            .pzn = ast.pzn
            .Leer1 = Space$(1)
            .wg = ast.wg1
            .Leer2 = Space$(1)
            .kurz = ast.kurz
            .meng = ast.meng
            .Leer3 = Space$(1)
            .meh = ast.meh
            .Leer4 = Space$(1)
        
            h$ = " "
            If (ast.vc = "S") Then
                h$ = "S"
            End If
            .vc = h$
            
            .rez = ast.rez
            .Leer5 = Space$(1)
            
            h$ = ""
            If (ass.vbm > 0) Then
                h$ = Format(ass.vbm, "0")
            End If
            .vbm = Right(Space$(3) + h$, 3)
            
            .bm = Right(Space$(4) + Format(ass.bm, "0"), 4)
            .mm = Right(Space$(3) + Format(ass.mm, "0"), 3)
            .Leer6 = Space$(1)
            .lldat = sDate(ass.lld)
            .Leer7 = Space$(1)
            .llm = Right(Space$(4) + Format(ass.llm, "0"), 4)
            .Leer8 = Space$(1)
            .kas1 = Left$(ast.kas, 1)
            .Leer9 = Space$(1)
            .uelief = Right(Space$(2) + Format(ass.Lief, "0"), 2)
            .CrLf = vbCrLf
        End With
        
        AnzGef% = AnzGef% + 1
        Put #MENGLIST%, , ListArtRec
    End If
    
    If (i Mod 100 = 0) Then
        frmFortschritt!lblBestVorsStatusWert(0).Caption = i
        frmFortschritt!lblBestVorsStatusWert(1).Caption = AnzGef%
        Dauer! = Timer - StartZeit!
        frmFortschritt!lblBestVorsDauerWert(0).Caption = Format$(Dauer! \ 60, "##0") + ":" + Format$(Dauer! Mod 60, "00")
        Prozent! = (i / lAnz) * 100!
        If (Prozent! > 0) Then
            GesamtDauer! = (Dauer! / Prozent!) * 100!
        Else
            GesamtDauer! = Dauer!
        End If
        RestDauer! = GesamtDauer! - Dauer!
        frmFortschritt!lblBestVorsDauerWert(1).Caption = Format$(RestDauer! \ 60, "##0") + ":" + Format$(RestDauer! Mod 60, "00")
        frmFortschritt!prgBestVors.Value = i
        frmFortschritt!lblBestVorsProzent.Caption = Format$(Prozent!, "##0") + " %"
        
        h$ = Format$(Prozent!, "##0") + " %"
        With frmFortschritt!picBestVorsProgress
            .Cls
            .CurrentX = (.ScaleWidth - .TextWidth(h$)) \ 2
            .CurrentY = (.ScaleHeight - .TextHeight(h$)) \ 2
            frmFortschritt!picBestVorsProgress.Print h$
            frmFortschritt!picBestVorsProgress.Line (0, 0)-((Prozent! * .ScaleWidth) \ 100, .ScaleHeight), vbHighlight, BF
'                Call BitBlt(.hdc, 0, 0, .ScaleWidth, .ScaleHeight, .hdc, 0, 0, &HCC0020)
        End With
        
        DoEvents
        If (FortschrittAbbruch% = True) Then
            Exit Do
        End If
    End If
    
    i = i + 1
    ArtikelRec.MoveNext
Loop

Close #MENGLIST%

'Call StopAnimation(frmListArt)

Call DefErrPop
End Sub

Function CheckListArt%()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("CheckListArt%")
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
Dim i%, j%, TuEs%, ret%

ret% = True

With frmListArt.flxListArt
    For i% = 1 To (.Rows - 1)
        TuEs% = 0
        For j% = 2 To 4
            If (Trim(.TextMatrix(i%, j%)) <> "") Then
                TuEs% = True
                Exit For
            End If
        Next j%
        
        If (TuEs%) Then
            ret% = CheckListArtZeile%(i%)
            If (ret% = 0) Then
                Exit For
            End If
        End If
    Next i%
End With

CheckListArt% = ret%

Call DefErrPop
End Function

Function CheckListArtZeile%(FlxRow%)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("CheckListArtZeile%")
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
Dim i%, l%, SortNr%, iTab%, iNr%, pos%, iTyp%, ret%, KeyInd%, KeyTyp%, ind%
Dim dVon#, dBis#, dWert#
Dim sWert$, von$, bis$, Pattern$, Key$, h$

ret% = True

With frmListArt.flxListArt
    Key$ = Trim(.TextMatrix(FlxRow%, 1))
    von$ = UCase(Trim(.TextMatrix(FlxRow%, 2)))
    bis$ = UCase(Trim(.TextMatrix(FlxRow%, 3)))
    Pattern$ = UCase(Trim(.TextMatrix(FlxRow%, 4)))
End With

KeyInd% = 0
With frmListArt.flxSortierung
    For i% = (.FixedRows) To (.Rows - 1)
        If (.TextMatrix(i%, 2) = Key$) Then
            KeyTyp% = Val(.TextMatrix(i%, 0))
            KeyInd% = Val(.TextMatrix(i%, 1))
            Exit For
        End If
    Next i%
End With
    
If (KeyInd% > 0) Then
    sWert$ = ListArtWert$(KeyInd%)

    If (KeyTyp% = 3) Then
        dVon# = iDate(von$)
        dBis# = iDate(bis$)
        dWert# = xVal(sWert$)
    ElseIf (KeyTyp% > 0) And (KeyTyp% < 4) Then
        dVon# = xVal(von$)
        dBis# = xVal(bis$)
        dWert# = xVal(sWert$)
    End If

    If (ret%) Then
        If (von$ <> "") Then
            l% = Len(von$)
            If (KeyTyp% = 0) Or (KeyTyp% = 4) Then
                If (Left$(sWert$, l%) < von$) Then
                    ret% = 0
                End If
            Else
                If (dWert# < dVon#) Then
                    ret% = 0
                End If
            End If
        End If
    End If
    If (ret%) Then
        If (bis$ <> "") Then
            l% = Len(bis$)
            If (KeyTyp% = 0) Or (KeyTyp% = 4) Then
                If (Left$(sWert$, l%) > bis$) Then
                    ret% = 0
                End If
            Else
                If (dWert# > dBis#) Then
                    ret% = 0
                End If
            End If
        End If
    End If
    If (ret%) Then
        If (Pattern$ <> "") Then
            If (KeyTyp% = 1) Or (KeyTyp% = 2) Or (KeyTyp% = 4) Then
                If (Left$(Pattern$, 1) <> ",") Then
                    Pattern$ = "," + Pattern$
                End If
                If (Right$(Pattern$, 1) <> ",") Then
                    Pattern$ = Pattern$ + ","
                End If
'                ret% = (InStr(Pattern$, "," + Trim(sWert$) + ",") > 0)
                
                ret% = 0
                Pattern$ = Mid$(Pattern$, 2)
                sWert$ = Trim(sWert$)
                Do
                    ind% = InStr(Pattern, ",")
                    If (ind% > 0) Then
                        h$ = Left$(Pattern$, ind% - 1)
                        Pattern$ = Mid$(Pattern$, ind% + 1)
                        If (InStr(sWert$, h$) > 0) Then
                            ret% = True
                            Exit Do
                        End If
                    Else
                        Exit Do
                    End If
                Loop
            Else
'                If (Trim(sWert$) <> "") Then
'                    Beep
'                End If
                ret% = PatternTest(Pattern$, sWert$)
            End If
        End If
    End If

End If

CheckListArtZeile% = ret%

Call DefErrPop
End Function

Function ListArtWert$(KeyInd%)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("ListArtWert$")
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
Dim iWg%
Dim NettoVk#, RohAufschlag#
Dim ret$
    
If (KeyInd% = 1) Then
    ret$ = ast.pzn
ElseIf (KeyInd% = 2) Then
    ret$ = ast.KurzNeu
ElseIf (KeyInd% = 3) Then
    ret$ = ast.MengNeu
ElseIf (KeyInd% = 4) Then
    ret$ = ast.meh
ElseIf (KeyInd% = 5) Then
    ret$ = Format(ast.Aep, "0.00")
ElseIf (KeyInd% = 6) Then
    ret$ = Format(ast.kp, "0.00")
ElseIf (KeyInd% = 7) Then
    ret$ = Format(ast.avp, "0.00")
ElseIf (KeyInd% = 8) Then
    ret$ = Format(ast.mw, "0")
ElseIf (KeyInd% = 9) Then
    ret$ = ast.ka
ElseIf (KeyInd% = 10) Then
    iWg% = Val(ast.wg)
    If (iWg% < 10) Then
        iWg% = iWg% * 10
    End If
    ret$ = Format(iWg%, "0")
ElseIf (KeyInd% = 11) Then
    ret$ = ast.wg1
ElseIf (KeyInd% = 12) Then
    ret$ = ast.wg2
ElseIf (KeyInd% = 13) Then
    ret$ = ast.herst
ElseIf (KeyInd% = 14) Then
    ret$ = ast.lic
ElseIf (KeyInd% = 15) Then
    ret$ = ast.vc
ElseIf (KeyInd% = 16) Then
    ret$ = ast.gc
ElseIf (KeyInd% = 17) Then
    ret$ = ast.Lac
ElseIf (KeyInd% = 18) Then
    ret$ = ast.rez
ElseIf (KeyInd% = 19) Then
    ret$ = ast.kas
ElseIf (KeyInd% = 20) Then
    ret$ = ast.kasz
ElseIf (KeyInd% = 21) Then
    ret$ = ast.Vnr
ElseIf (KeyInd% = 22) Then
    ret$ = ast.kz
ElseIf (KeyInd% = 23) Then
    ret$ = ast.abl
ElseIf (KeyInd% = 24) Then
    ret$ = Format(ast.ArtGruppe, "0")
ElseIf (KeyInd% = 25) Then
    ret$ = Format(ass.Lief, "0")
ElseIf (KeyInd% = 26) Then
    ret$ = ass.halt
ElseIf (KeyInd% = 27) Then
    ret$ = Format(ass.lld, "0")
ElseIf (KeyInd% = 28) Then
    ret$ = Format(ass.llm, "0")
ElseIf (KeyInd% = 29) Then
    ret$ = Format(ass.abl1, "0")
ElseIf (KeyInd% = 30) Then
    ret$ = Format(ass.abl2, "0")
ElseIf (KeyInd% = 31) Then
    ret$ = Format(ass.vbm, "0")
ElseIf (KeyInd% = 32) Then
    ret$ = Format(ass.vmm, "0")
ElseIf (KeyInd% = 33) Then
    ret$ = Format(ass.bm, "0")
ElseIf (KeyInd% = 34) Then
    ret$ = Format(ass.mm, "0")
ElseIf (KeyInd% = 35) Then
    ret$ = Format(ass.opt, "0.00")
ElseIf (KeyInd% = 36) Then
    ret$ = ass.pp
ElseIf (KeyInd% = 37) Then
    ret$ = Format(ass.poslag, "0")
ElseIf (KeyInd% = 38) Then
    ret$ = ass.ean
ElseIf (KeyInd% = 39) Then
    ret$ = Format(ass.pk, "0")
ElseIf (KeyInd% = 40) Then
    ret$ = Format(ass.tplatz, "0")
ElseIf (KeyInd% = 41) Then
    ret$ = Format(ass.tlager, "0")
ElseIf (KeyInd% = 42) Then
    ret$ = Format(ass.tmm, "0")
ElseIf (KeyInd% = 43) Then
    ret$ = Format(ass.llief(0), "0")
ElseIf (KeyInd% = 44) Then
    ret$ = Format(ass.lldat(0), "0")
ElseIf (KeyInd% = 45) Then
    ret$ = Format(ass.llrm(0), "0")
ElseIf (KeyInd% = 46) Then
    ret$ = Format(ass.llnm(0), "0")
ElseIf (KeyInd% = 47) Then
    ret$ = Format(ass.fplatz, "0")
ElseIf (KeyInd% = 48) Then
    ret$ = Format(ass.flager, "0")
ElseIf (KeyInd% = 49) Then
    ret$ = Format(ass.fmm, "0")
ElseIf (KeyInd% = 50) Then
    ret$ = Format(ass.Max(0), "0")
ElseIf (KeyInd% = 51) Then
    ret$ = Format(ass.akt(0), "0")
ElseIf (KeyInd% = 52) Then
    ret$ = Format(ass.min(0), "0")
ElseIf (KeyInd% = 53) Then
    ret$ = Format(ass.Max(1), "0")
ElseIf (KeyInd% = 54) Then
    ret$ = Format(ass.akt(1), "0")
ElseIf (KeyInd% = 55) Then
    ret$ = Format(ass.min(1), "0")
ElseIf (KeyInd% = 56) Then
    ret$ = Format(ass.Max(2), "0")
ElseIf (KeyInd% = 57) Then
    ret$ = Format(ass.akt(2), "0")
ElseIf (KeyInd% = 58) Then
    ret$ = Format(ass.min(2), "0")
ElseIf (KeyInd% = 59) Then
    ret$ = Format(ass.Max(3), "0")
ElseIf (KeyInd% = 60) Then
    ret$ = Format(ass.akt(3), "0")
ElseIf (KeyInd% = 61) Then
    ret$ = Format(ass.min(3), "0")
ElseIf (KeyInd% = 62) Then
    ret$ = Format(ass.vkdat(9), "0")
ElseIf (KeyInd% = 63) Then
    ret$ = Format(ass.vkmng(9), "0")
ElseIf (KeyInd% = 64) Then
    ret$ = Format(ass.anlage, "0")
ElseIf (KeyInd% = 65) Then
    ret$ = ass.Lac2
ElseIf (KeyInd% = 66) Then
    RohAufschlag# = 0#
    If (ast.Aep > 0) Then
        NettoVk# = ast.avp / (100# + para.Mwst(Val(ast.mw))) * 100#
        RohAufschlag# = (NettoVk# - ast.Aep) * 100# / ast.Aep
    End If
    ret$ = Format(RohAufschlag#, "0.00")
ElseIf (KeyInd% = 67) Then
    ret$ = Format(ast.Aep * ass.poslag, "0.00")
ElseIf (KeyInd% = 68) Then
    ret$ = Format(ass.BesorgerVorrat, "0")
End If

ListArtWert$ = UCase(ret$)

Call DefErrPop
End Function

Function OpDateAdd%(Typ$, add%, iDatum%)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("OpDateAdd%")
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
Dim ret%, m%, y%, xx%
Dim sDatum$

ret% = iDatum%
If (add% = 0) Or (iDatum% = 0) Then
    OpDateAdd% = ret%
    Call DefErrPop: Exit Function
End If

Select Case UCase$(Typ$)
    Case "D"
        ret% = iDatum% + add%
    
    Case "M"
        sDatum$ = sDate(iDatum%)
        m% = Val(Mid$(sDatum$, 3, 2))
        y% = Val(Mid$(sDatum$, 5, 2))
        For xx% = Sgn(add%) To add% Step Sgn(add%)
            m% = m% + Sgn(add%)
            If (m% > 12) Then
                m% = 1
                y% = y% + 1
                If (y% > 99) Then
                    y% = y% - 100
                End If
            ElseIf (m% < 1) Then
                m% = 12
                y% = y% - 1
                If (y% < 0) Then
                    y% = y% + 100
                End If
            End If
        Next xx%
        sDatum$ = Left$(sDatum$, 2) + Right$(Str$(m%), 2) + Right$(Str$(y%), 2)
        Do
            ret% = iDate(sDatum$)
            If (ret% = 0) Then
                sDatum$ = Right$(Str$(Val(Left$(sDatum$, 2)) - 1), 2) + Mid$(sDatum$, 3)
            End If
        Loop While (ret% = 0)
    
    Case "Y"
        sDatum$ = sDate(iDatum%)
        y% = Val(Mid$(sDatum$, 5, 2))
        y% = y% + add%
        If (y% > 99) Then
            y% = y% - 100
        End If
        If (y% < 0) Then
            y% = y% + 100
        End If
        sDatum$ = Left$(sDatum$, 4) + Right$(Str$(y%), 2)
        ret% = iDate(sDatum$)
End Select

OpDateAdd% = ret%

Call DefErrPop
End Function

Function DruckeVerfallListe%()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("DruckeVerfallListe%")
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
Dim i%, j%, k%, ind%, Erst%, ErstZeile%, ze%, Hochformat%
Dim GesLagerwert#
Dim tx$, h$, h2$, jjmm$, Altjjmm$

Hochformat% = True
If (KontrollenModus% = 0) Then
    Hochformat% = (MessageBox("Ausdruck im Querformat ?", vbQuestion Or vbYesNo Or vbDefaultButton2) <> vbYes)
End If
If (Hochformat%) Then
    Printer.Orientation = vbPRORPortrait
Else
    Printer.Orientation = vbPRORLandscape
End If

Call StartAnimation(Me, "Ausdruck wird erstellt ...")

h$ = Me.Caption
ind% = InStr(h$, " ")
If (ind% > 0) Then
    BezugTitel$ = Left$(h$, ind% - 1)
    BezugKopfTxt$ = Mid$(h$, ind% + 1)
End If

'''''''''''''''
If (KontrollenModus% = 0) Then
    AnzDruckSpalten% = flxarbeit(0).Cols - 3
Else
    AnzDruckSpalten% = 15
End If
ReDim DruckSpalte(AnzDruckSpalten% - 1)

With DruckSpalte(0)
    .Titel = "PZN"
    .TypStr = String$(8, "9")
    .Ausrichtung = "L"
End With
With DruckSpalte(1)
    .Titel = "A R T I K E L"
    .TypStr = String$(35, "X")  '28
    .Ausrichtung = "L"
End With
With DruckSpalte(2)
    'Menge
    .Titel = ""
    .TypStr = String$(6, "X")
    .Ausrichtung = "R"
End With
With DruckSpalte(3)
    'Meh
    .Titel = ""
    .TypStr = String$(5, "X")
    .Ausrichtung = "L"
End With

If (KontrollenModus% = 0) Then
    With DruckSpalte(4)
        'Wg
        .Titel = "Wg"
        .TypStr = String$(2, "X")
        .Ausrichtung = "Z"
    End With

    Select Case KontrollenTyp%
        Case 0
            With DruckSpalte(5)
                'S
                .Titel = "S"
                .TypStr = String$(2, "X")
                .Ausrichtung = "Z"
            End With
            With DruckSpalte(6)
                'Rez
                .Titel = "Rez"
                .TypStr = String$(2, "X")
                .Ausrichtung = "L"
            End With
            With DruckSpalte(7)
                'vBM
                .Titel = "vBM"
                .TypStr = String$(4, "9")
                .Ausrichtung = "R"
            End With
            With DruckSpalte(8)
                'BM
                .Titel = "BM"
                .TypStr = String$(4, "9")
                .Ausrichtung = "R"
            End With
            With DruckSpalte(9)
                'MM
                .Titel = "MM"
                .TypStr = String$(4, "9")
                .Ausrichtung = "R"
            End With
            With DruckSpalte(10)
                'l.Ldat
                .Titel = "l.Ldat"
                .TypStr = String$(8, "9")
                .Ausrichtung = "R"
            End With
            With DruckSpalte(11)
                'l.Lmenge
                .Titel = "l.Lmenge"
                .TypStr = String$(7, "9")
                .Ausrichtung = "R"
            End With
            With DruckSpalte(12)
                '*
                .Titel = "*"
                .TypStr = String$(2, "X")
                .Ausrichtung = "Z"
            End With
            With DruckSpalte(13)
                'Lief
                .Titel = "Lief"
                .TypStr = String$(4, "9")
                .Ausrichtung = "R"
            End With
            With DruckSpalte(14)
                'POS
                .Titel = "POS"
                .TypStr = String$(4, "9")
                .Ausrichtung = "R"
            End With
            With DruckSpalte(15)
                'Int. Streichung
                .Titel = "iS"
                .TypStr = String$(2, "X")
                .Ausrichtung = "Z"
            End With
            
        Case 1
            With DruckSpalte(5)
                'Aep
                .Titel = "Aep"
                .TypStr = String$(8, "9")
                .Ausrichtung = "R"
            End With
            With DruckSpalte(6)
                'Festbetr.
                .Titel = flxarbeit(0).TextMatrix(0, 7)  ' "Festbetr."
                .TypStr = String$(8, "9")
                .Ausrichtung = "R"
            End With
            With DruckSpalte(7)
                'Avp
                .Titel = "Avp"
                .TypStr = String$(8, "9")
                .Ausrichtung = "R"
            End With
            
        Case 2
            For i% = 5 To 12
                With DruckSpalte(i%)
                    'Statistikwerte
                    .Titel = flxarbeit(0).TextMatrix(0, i% + 1)
                    .TypStr = String$(6, "9")
                    .Ausrichtung = "R"
                End With
            Next i%
            With DruckSpalte(13)
                'POS
                .Titel = "POS"
                .TypStr = String$(4, "9")
                .Ausrichtung = "R"
            End With
        
        Case 3
            With DruckSpalte(5)
                'Aep
                .Titel = "Aep"
                .TypStr = String$(8, "9")
                .Ausrichtung = "R"
            End With
            With DruckSpalte(6)
                'POS
                .Titel = "POS"
                .TypStr = String$(5, "9")
                .Ausrichtung = "R"
            End With
            With DruckSpalte(7)
                'Lagerwert
                .Titel = "Lagerwert"
                .TypStr = String$(8, "9")
                .Ausrichtung = "R"
            End With
            
        Case 4
            With DruckSpalte(1)
'                .Titel = "A R T I K E L"
                .TypStr = String$(23, "X")
'                .Ausrichtung = "L"
            End With
            For i% = 5 To 15
                With DruckSpalte(i%)
                    'Umsatzwerte
                    .Titel = flxarbeit(0).TextMatrix(0, i% + 1)
                    .TypStr = String$(9, "9")
                    .Ausrichtung = "R"
                End With
            Next i%
            For i% = 5 To 6
                With DruckSpalte(i%)
                    .TypStr = String$(7, "9")
                End With
            Next i%
            For i% = 7 To 13 Step 3
                With DruckSpalte(i%)
                    .TypStr = String$(8, "9")
                End With
            Next i%
    End Select
Else
    With DruckSpalte(4)
        .Titel = "S"
        .TypStr = String$(2, "X")
        .Ausrichtung = "Z"
    End With
    With DruckSpalte(5)
        .Titel = "IntS"
        .TypStr = String$(4, "X")
        .Ausrichtung = "Z"
    End With
    With DruckSpalte(6)
        .Titel = "Ku/La"
        .TypStr = String$(4, "X")
        .Ausrichtung = "Z"
    End With
    With DruckSpalte(7)
        .Titel = "l.LiefDat"
        .TypStr = String$(7, "9")
        .Ausrichtung = "R"
    End With
    With DruckSpalte(8)
        .Titel = "Verfall1"
        .TypStr = String$(6, "9")
        .Ausrichtung = "Z"
    End With
    With DruckSpalte(9)
        If (VerfallDbOk) Then
            .Titel = "Best1"
            .TypStr = String$(6, "9")
        Else
            .Titel = ""
            .TypStr = String$(1, "9")
        End If
        .Ausrichtung = "Z"
    End With
    With DruckSpalte(10)
        .Titel = "Verfall2"
        .TypStr = String$(6, "9")
        .Ausrichtung = "Z"
    End With
    With DruckSpalte(11)
        If (VerfallDbOk) Then
            .Titel = "Best2"
            .TypStr = String$(6, "9")
        Else
            .Titel = ""
            .TypStr = String$(1, "9")
        End If
        .Ausrichtung = "Z"
    End With
    With DruckSpalte(12)
        .Titel = "Lac"
        .TypStr = String$(3, "X")
        .Ausrichtung = "Z"
    End With
    With DruckSpalte(13)
        'POS
        .Titel = "POS"
        .TypStr = String$(4, "9")
        .Ausrichtung = "R"
    End With
    With DruckSpalte(14)
        .Titel = "Korr"
        .TypStr = String$(6, "9")
        .Ausrichtung = "Z"
    End With
End If

Call InitDruckZeile(True)

If (DruckAusDatei%) Then
    DruckeVerfallListe% = DruckeVerfallListeAusDATEI%
Else
    DruckSeite% = 0
    ze% = 0
                
    Erst% = True
    ErstZeile% = True
    Altjjmm$ = ""
    
    With flxarbeit(0)
        For i% = 1 To (.Rows - 1)
            
            If (ErstZeile%) Then
                Call DruckBezugKopf((KontrollenModus% = 0) Or (KontrollenSort% <> 0))
                ErstZeile% = 0
                ze% = 0
            End If
            
            If (KontrollenModus% = 1) And (KontrollenSort% = 0) Then
                jjmm$ = Mid$(.TextMatrix(i%, 1), 4)
                If (jjmm$ <> Altjjmm$) Or (ze% = 0) Then
                    If (Printer.CurrentY > Printer.ScaleHeight - 2000) Then
                        Call DruckFuss
                        Call DruckBezugKopf((KontrollenModus% = 0) Or (KontrollenSort% <> 0))
                    End If
                    If (Left$(.TextMatrix(i%, 1), 1) = "L") Then
                        h$ = "Langläufer - noch auf Lager ?"
                    ElseIf (jjmm$ = "0000") Then
                        h$ = "bereits abgelaufen !"
                    Else
                        h$ = Right$(jjmm$, 2) + "-20" + Left$(jjmm$, 2)
                    End If
                    Call DruckeVerfallHeader(h$)
                    ze% = 0
                    Altjjmm$ = jjmm$
                End If
            End If
                
            h$ = ""
            k% = 0
            For j% = 0 To (AnzDruckSpalten% - 1)
                If (j% = 1) Then
                    k% = k% + 1
                End If
                
                h2$ = .TextMatrix(i%, k%)
                If (KontrollenModus% = 0) And (KontrollenTyp% = 2) Then
                    If (j% >= 5) And (j% <= 12) Then
                        If (Trim(h2$) = "") Then
                            h2$ = "-"
                        End If
                    End If
                End If
                
                h$ = h$ + h2$ + vbTab
                k% = k% + 1
            Next j%
            
            Call DruckZeile(h$)
            
            If (KontrollenModus% = 0) And (KontrollenTyp% = 3) Then
                GesLagerwert# = GesLagerwert# + xVal(.TextMatrix(i%, 8))
            End If
                    
            ze% = ze% + 1
            If (ze% Mod 3 = 0) Then
                Printer.CurrentY = Printer.CurrentY + 60
            End If
                    
            If (Printer.CurrentY > Printer.ScaleHeight - 1000) Then
                Call DruckFuss
                Call DruckBezugKopf((KontrollenModus% = 0) Or (KontrollenSort% <> 0))
                ze% = 0
            End If
        Next i%
    End With
        
    If (KontrollenModus% = 0) Then
        If (KontrollenTyp% = 3) Then
            Call DruckGesamtLagerwert(GesLagerwert#)
        ElseIf (KontrollenTyp% = 4) Then
            Call DruckSumUmsatz
        End If
    End If

    If (ErstZeile% = 0) Then
    '    Call DruckBezugSumme
        Call DruckFuss(False)
        Printer.EndDoc
    End If

    DruckeVerfallListe% = Not (ErstZeile%)
End If
                
Call StopAnimation(Me)

Call DefErrPop
End Function

Sub DruckGesamtLagerwert(GesLagerwert#)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("DruckGesamtLagerwert")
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
Dim l&, he&, i%, pos%, X%, y%, GesBreite&, KuNr%
Dim h$, heute$, SeitenNr$, header$

With Printer
    .Font.Size = DruckFontSize% + 2
    .Font.Bold = True
    
    y% = Printer.CurrentY
    GesBreite& = DruckSpalte(AnzDruckSpalten% - 1).StartX + DruckSpalte(AnzDruckSpalten% - 1).BreiteX
    Printer.Line (DruckSpalte(0).StartX, y%)-(GesBreite&, y%)

    y% = .CurrentY
    .CurrentY = y% + 60

    X% = DruckSpalte(4).StartX - 600
    .CurrentX = X%
    Printer.Print "Lagerwert GESAMT";
    h$ = Format(GesLagerwert#, "### ##0.00")
    .CurrentX = DruckSpalte(7).StartX + DruckSpalte(7).BreiteX - .TextWidth(h$)
    Printer.Print h$
    
    .Font.Bold = False
End With

Call DefErrPop
End Sub

Sub DruckSumUmsatz()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("DruckSumUmsatz")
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
Dim l&, he&, i%, pos%, X%, y%, GesBreite&, KuNr%
Dim h$, heute$, SeitenNr$, header$

With Printer
    .Font.Size = DruckFontSize% '+ 2
    .Font.Bold = True
    
    y% = Printer.CurrentY
    GesBreite& = DruckSpalte(AnzDruckSpalten% - 1).StartX + DruckSpalte(AnzDruckSpalten% - 1).BreiteX
    Printer.Line (DruckSpalte(0).StartX, y%)-(GesBreite&, y%)

    y% = .CurrentY
    .CurrentY = y% + 60

    With flxSummen
        h$ = .TextMatrix(0, 0) + vbTab
        For i% = 1 To 6
            h$ = h$ + vbTab
        Next i%
        For i% = 1 To (.Cols - 1)
            h$ = h$ + .TextMatrix(0, i%) + vbTab
        Next i%
    End With
    Call DruckZeile(h$)
    
    .Font.Bold = False
End With

Call DefErrPop
End Sub

Function DruckeVerfallListeAusDATEI%()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("DruckeVerfallListeAusDATEI%")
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
Dim i%, j%, k%, ab%, ind%, Erst%, ze%, ErstZeile%, LIST_ID%
Dim GesLagerwert#
Dim s$, h$, h2$, sTextMatrix$(50)

Call HoleArtikelListeInDATEI

DruckSeite% = 0
ze% = 0
            
Erst% = True
ErstZeile% = True

LIST_ID% = FileOpen("menglxxx.dat", "I")
Do
    If (EOF(LIST_ID%)) Then
        Exit Do
    End If
    
    Line Input #LIST_ID%, s$
    h2$ = s$
    ind% = InStr(h2$, vbTab)
    h2$ = Mid$(h2$, ind% + 1)   'Sort-Kriterium weg!
    k% = 0
    For i% = 0 To 50
        ind% = InStr(h2$, vbTab)
        If (ind% > 0) Then
            If (i% <> 1) Then
                sTextMatrix$(k%) = Left$(h2$, ind% - 1)
                k% = k% + 1
            End If
            h2$ = Mid$(h2$, ind% + 1)
        Else
            Exit For
        End If
    Next i%
    
    If (ErstZeile%) Then
        Call DruckBezugKopf((KontrollenModus% = 0) Or (KontrollenSort% <> 0))
        ErstZeile% = 0
        ze% = 0
    End If
    
    
    
    h$ = ""
    For j% = 0 To 4
        h$ = h$ + sTextMatrix$(j%) + vbTab
    Next j%
    If (KontrollenTyp% = 0) Then
        ab% = 6
    ElseIf (KontrollenTyp% = 1) Then
        ab% = 21
    ElseIf (KontrollenTyp% = 2) Then
        ab% = 24
    ElseIf (KontrollenTyp% = 3) Then
        ab% = 33
    Else
        ab% = 36
    End If
    ab% = ab% - 1 'wegen der leeren Spalte!
    For j% = 5 To (flxarbeit(0).Cols - 3)
        h2$ = sTextMatrix$(ab% + (j% - 5))
        If (KontrollenModus% = 0) And (KontrollenTyp% = 2) Then
            If (Trim(h2$) = "") Then
                h2$ = "-"
            End If
        End If
        
        h$ = h$ + h2$ + vbTab
    Next j%
    
    Call DruckZeile(h$)
    
    If (KontrollenModus% = 0) And (KontrollenTyp% = 3) Then
        GesLagerwert# = GesLagerwert# + xVal(sTextMatrix$(34))
    End If
            
    ze% = ze% + 1
    If (ze% Mod 3 = 0) Then
        Printer.CurrentY = Printer.CurrentY + 60
    End If
            
    If (Printer.CurrentY > Printer.ScaleHeight - 1000) Then
        Call DruckFuss
        Call DruckBezugKopf((KontrollenModus% = 0) Or (KontrollenSort% <> 0))
        ze% = 0
    End If
Loop
Close #LIST_ID%
    
If (KontrollenModus% = 0) And (KontrollenTyp% = 3) Then
    Call DruckGesamtLagerwert(GesLagerwert#)
End If

If (ErstZeile% = 0) Then
'    Call DruckBezugSumme
    Call DruckFuss(False)
    Printer.EndDoc
End If

DruckeVerfallListeAusDATEI% = Not (ErstZeile%)

Call DefErrPop
End Function

Private Sub picBack_MouseMove(index As Integer, Button As Integer, Shift As Integer, X As Single, y As Single)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("picBack_MouseMove")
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
Static OrgX!, OrgY!

If (picToolTip.Visible = True) Then
    picToolTip.Visible = False
End If

If (para.Newline) Then
    If (Abs(X - OrgX) > 15) Or (Abs(y - OrgY) > 15) Then
        OrgX = X
        OrgY = y
        
        Call opToolbar.ShowToolbar
    End If
End If

Call DefErrPop
End Sub

Private Sub flxarbeit_MouseMove(index As Integer, Button As Integer, Shift As Integer, X As Single, y As Single)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("flxarbeit_MouseMove")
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
Static OrgX!, OrgY!

If (picToolTip.Visible = True) Then
    picToolTip.Visible = False
End If

If (para.Newline) Then
    If (Abs(X - OrgX) > 15) Or (Abs(y - OrgY) > 15) Then
        OrgX = X
        OrgY = y
        
        Call opToolbar.ShowToolbar
    End If
End If

Call DefErrPop
End Sub

Private Sub picToolbar_MouseDown(Button As Integer, Shift As Integer, X As Single, y As Single)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("picToolbar_MouseDown")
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

If (para.Newline) Then
'    Call opToolbar.ShowToolbar
    Call opToolbar.Click(X)
Else
    picToolbar.Drag (vbBeginDrag)
    opToolbar.DragX = X
    opToolbar.DragY = y
End If

Call DefErrPop
End Sub

Private Sub picToolbar_MouseMove(Button As Integer, Shift As Integer, X As Single, y As Single)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("picToolbar_MouseMove")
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
Dim i%, cmdToolbarSize%, xx%, loch%, IconWidth%, index%
Dim h$
Static OrgX!, OrgY!

If (para.Newline) Then
    If (Abs(X - OrgX) > 15) Or (Abs(y - OrgY) > 15) Then
        OrgX = X
        OrgY = y
        
'        Call opToolbar.ShowToolbar
        Call opToolbar.MouseMove(X)
    End If
End If

Call DefErrPop
End Sub



