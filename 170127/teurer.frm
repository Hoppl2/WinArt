VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{6B7E6392-850A-101B-AFC0-4210102A8DA7}#1.3#0"; "COMCTL32.OCX"
Object = "{FE0065C0-1B7B-11CF-9D53-00AA003C9CB6}#1.1#0"; "COMCT232.OCX"
Begin VB.Form frmTeurer 
   ClientHeight    =   7710
   ClientLeft      =   60
   ClientTop       =   720
   ClientWidth     =   13380
   BeginProperty Font 
      Name            =   "Arial"
      Size            =   9.75
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "teurer.frx":0000
   KeyPreview      =   -1  'True
   LinkMode        =   1  'Quelle
   LinkTopic       =   "Fernsteuerung"
   ScaleHeight     =   0
   ScaleWidth      =   0
   Begin VB.ListBox lstSortierung 
      Height          =   300
      Left            =   6960
      Sorted          =   -1  'True
      TabIndex        =   19
      Top             =   240
      Visible         =   0   'False
      Width           =   855
   End
   Begin VB.PictureBox picTemp 
      Height          =   375
      Left            =   11760
      ScaleHeight     =   315
      ScaleWidth      =   915
      TabIndex        =   18
      TabStop         =   0   'False
      Top             =   2280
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
      Left            =   11640
      ScaleHeight     =   360
      ScaleWidth      =   1095
      TabIndex        =   17
      TabStop         =   0   'False
      Top             =   0
      Visible         =   0   'False
      Width           =   1095
   End
   Begin VB.PictureBox picAnimationBack 
      Appearance      =   0  '2D
      BackColor       =   &H80000018&
      ForeColor       =   &H80000008&
      Height          =   2400
      Left            =   3720
      ScaleHeight     =   2370
      ScaleWidth      =   5625
      TabIndex        =   13
      Top             =   1080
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
      Top             =   1200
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
         HighLight       =   2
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
         Left            =   360
         TabIndex        =   16
         TabStop         =   0   'False
         Top             =   -120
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
   Begin ComctlLib.ImageList imgToolbar 
      Index           =   3
      Left            =   12240
      Top             =   1080
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      MaskColor       =   12632256
      _Version        =   327682
   End
   Begin ComctlLib.ImageList imgToolbar 
      Index           =   4
      Left            =   12240
      Top             =   1680
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      MaskColor       =   12632256
      _Version        =   327682
   End
   Begin ComctlLib.ImageList imgToolbar 
      Index           =   2
      Left            =   12240
      Top             =   480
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
            Picture         =   "teurer.frx":0442
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "teurer.frx":06D4
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "teurer.frx":09EE
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "teurer.frx":0D08
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "teurer.frx":0F9A
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "teurer.frx":122C
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "teurer.frx":1546
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "teurer.frx":17D8
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "teurer.frx":1AF2
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "teurer.frx":1D84
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "teurer.frx":2016
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "teurer.frx":22A8
            Key             =   ""
         EndProperty
         BeginProperty ListImage13 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "teurer.frx":253A
            Key             =   ""
         EndProperty
         BeginProperty ListImage14 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "teurer.frx":27CC
            Key             =   ""
         EndProperty
         BeginProperty ListImage15 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "teurer.frx":2A5E
            Key             =   ""
         EndProperty
         BeginProperty ListImage16 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "teurer.frx":2CF0
            Key             =   ""
         EndProperty
         BeginProperty ListImage17 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "teurer.frx":2F82
            Key             =   ""
         EndProperty
         BeginProperty ListImage18 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "teurer.frx":3214
            Key             =   ""
         EndProperty
         BeginProperty ListImage19 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "teurer.frx":34A6
            Key             =   ""
         EndProperty
         BeginProperty ListImage20 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "teurer.frx":3738
            Key             =   ""
         EndProperty
         BeginProperty ListImage21 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "teurer.frx":39CA
            Key             =   ""
         EndProperty
         BeginProperty ListImage22 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "teurer.frx":3CE4
            Key             =   ""
         EndProperty
         BeginProperty ListImage23 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "teurer.frx":3FFE
            Key             =   ""
         EndProperty
         BeginProperty ListImage24 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "teurer.frx":4318
            Key             =   ""
         EndProperty
         BeginProperty ListImage25 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "teurer.frx":4632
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
            Picture         =   "teurer.frx":494C
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "teurer.frx":4A5E
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "teurer.frx":4CF0
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "teurer.frx":500A
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "teurer.frx":529C
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "teurer.frx":53AE
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "teurer.frx":5640
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "teurer.frx":58D2
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "teurer.frx":5BEC
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "teurer.frx":5E7E
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "teurer.frx":6110
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "teurer.frx":63A2
            Key             =   ""
         EndProperty
         BeginProperty ListImage13 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "teurer.frx":6634
            Key             =   ""
         EndProperty
         BeginProperty ListImage14 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "teurer.frx":68C6
            Key             =   ""
         EndProperty
         BeginProperty ListImage15 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "teurer.frx":6B58
            Key             =   ""
         EndProperty
         BeginProperty ListImage16 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "teurer.frx":6DEA
            Key             =   ""
         EndProperty
         BeginProperty ListImage17 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "teurer.frx":707C
            Key             =   ""
         EndProperty
         BeginProperty ListImage18 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "teurer.frx":7396
            Key             =   ""
         EndProperty
         BeginProperty ListImage19 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "teurer.frx":74A8
            Key             =   ""
         EndProperty
         BeginProperty ListImage20 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "teurer.frx":75BA
            Key             =   ""
         EndProperty
         BeginProperty ListImage21 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "teurer.frx":76CC
            Key             =   ""
         EndProperty
         BeginProperty ListImage22 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "teurer.frx":79E6
            Key             =   ""
         EndProperty
         BeginProperty ListImage23 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "teurer.frx":7D00
            Key             =   ""
         EndProperty
         BeginProperty ListImage24 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "teurer.frx":801A
            Key             =   ""
         EndProperty
         BeginProperty ListImage25 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "teurer.frx":8334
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
         Caption         =   ""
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
         Caption         =   ""
         Enabled         =   0   'False
         Index           =   3
         Shortcut        =   {F5}
      End
      Begin VB.Menu mnuBearbeitenInd 
         Caption         =   "&Drucken"
         Index           =   4
         Shortcut        =   {F6}
      End
      Begin VB.Menu mnuBearbeitenInd 
         Caption         =   ""
         Enabled         =   0   'False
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
         Caption         =   ""
         Enabled         =   0   'False
         Index           =   11
         Shortcut        =   +{F4}
      End
      Begin VB.Menu mnuBearbeitenInd 
         Caption         =   "S&tatistik"
         Index           =   12
         Shortcut        =   +{F5}
      End
      Begin VB.Menu mnuBearbeitenInd 
         Caption         =   ""
         Enabled         =   0   'False
         Index           =   13
         Shortcut        =   +{F6}
      End
      Begin VB.Menu mnuBearbeitenInd 
         Caption         =   ""
         Enabled         =   0   'False
         Index           =   14
         Shortcut        =   +{F7}
      End
      Begin VB.Menu mnuBearbeitenInd 
         Caption         =   ""
         Enabled         =   0   'False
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
      Begin VB.Menu mnuDummy8 
         Caption         =   "-"
      End
      Begin VB.Menu mnuZusatzInfo 
         Caption         =   "Artikel-S&tatistik"
      End
   End
End
Attribute VB_Name = "frmTeurer"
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
    
Dim KontrollenTyp%
Dim KontrollenSort%
Dim KontrollenSortStr$(3)
Dim KontrollenTypStr$(1)

Dim ArtikelStatistik%

Dim AnzZeilen%, SumZeilen#(1)

Private Const DefErrModul = "TEURER.FRM"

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
Dim lColor&
Dim h$
Static EnabledArray%(20)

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
'        With flxarbeit(0)
'            .SelectionMode = flexSelectionByRow
'            .col = 0
'            .ColSel = .Cols - 1
'
'            If (para.Newline) Then
'                If (.SelectionMode = flexSelectionFree) Then
'                    lColor = RGB(135, 61, 52)
'                Else
'                    lColor = RGB(232, 217, 172)
'                End If
'            Else
'                lColor = vbHighlight
'            End If
'            .BackColorSel = lColor
'        End With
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
'
''Me.Caption = ProgrammName$ + lblArbeit(NeuerModus%).Caption
        
KeinRowColChange% = True
Call opBereich.WechselModus(NeuerModus)
KeinRowColChange% = False

opToolbar.ShowToolbar
ProgrammModus% = NeuerModus%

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
        flxInfo(0).col = 1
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
Dim h$, FormStr$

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

KontrollenSort% = 0
KontrollenTyp% = 0
    
KontrollenSortStr$(0) = "Sortierung nach d*BM"
KontrollenSortStr$(1) = "Sortierung alphabetisch"
KontrollenSortStr$(2) = "Sortierung nach Hersteller"
KontrollenSortStr$(3) = "Sortierung nach Lagerwert-Änderung"

KontrollenTypStr$(0) = "TEURER werdende Lagerartikel"
KontrollenTypStr$(1) = "BILLIGER werdende Lagerartikel"

ProgrammModus% = 0

With flxarbeit(0)
    .Cols = 17
    .Rows = 2
    .FixedRows = 1
    FormStr$ = "<PZN|<Name|>Menge|^Meh|<Herst|>EkAlt|>EkNeu|>POS|>d*POS|>BM|>d*BM||||||"
    .FormatString = FormStr$
    
    .SelectionMode = flexSelectionByRow
End With
        
With flxSummen
    .Cols = 7
    .Rows = 2
    .FixedCols = 0
    .FixedRows = 0
    .Rows = 2
End With
    
Call HoleTeurerBilliger
    
'mnuBearbeitenInd(MENU_F3).Enabled = False
mnuBearbeitenInd(MENU_F4).Enabled = False
mnuBearbeitenInd(MENU_F7).Enabled = False
'mnuBearbeitenInd(MENU_SF3).Enabled = False
'mnuBearbeitenInd(MENU_SF4).Enabled = True
mnuBearbeitenInd(MENU_SF6).Enabled = False
mnuBearbeitenInd(MENU_SF7).Enabled = False
mnuBearbeitenInd(MENU_SF8).Enabled = False
For i% = 0 To 7
    cmdToolbar(i% + 1).Enabled = mnuBearbeitenInd(i%).Enabled
Next i%
For i% = 8 To 15
    cmdToolbar(i% + 1).Enabled = mnuBearbeitenInd(i% + 1).Enabled
Next i%

mnuBearbeitenLayout.Enabled = False
flxInfo(0).Enabled = False


Call WechselModus(1)
Call WechselModus(0)

Call InitAnimation

HochfahrenAktiv% = False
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
    txt$ = Trim(.TextMatrix(.row, 1)) + "  " + Trim(.TextMatrix(.row, 2)) + .TextMatrix(.row, 3)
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
'            With flxarbeit(0)
'                StammdatenPzn$ = .TextMatrix(.row, 0)
'            End With
'            Unload Me
        End If
    
    Case MENU_F3
        KontrollenTyp% = (KontrollenTyp% + 1) Mod 2
        Call HoleTeurerBilliger
    
    Case MENU_F5
        
    Case MENU_F6
        Call DruckeTeurerBilliger
    
    Case MENU_F7
        
    Case MENU_F8
        Call ZusatzFenster(ZUSATZ_ARTIKEL, pzn$, txt$)
    
    Case MENU_SF2
        Call AnzeigeFenster(TEXT_BESTELLSTATUS, pzn$, txt$)
    
    Case MENU_SF3
        KontrollenSort% = (KontrollenSort% + 1) Mod 4
        Call SortTeurerBilliger
        
    Case MENU_SF4
    
    Case MENU_SF5
        Call ZeigeStatistik(pzn$)
        
    Case MENU_SF6
    
    Case MENU_SF7
    
    Case MENU_SF8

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

If (HochfahrenAktiv%) Then Call DefErrPop: Exit Sub

If (Me.WindowState = vbMinimized) Then Call DefErrPop: Exit Sub

Call opBereich.ResizeWindow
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
    With flxarbeit(0)
        h$ = .TextMatrix(.row, 4)
    End With
    Call DruckeTeurerBilliger(h$)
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
Dim i%, row%, iRow%, iCol%
Dim pzn$, AktHerst$
    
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

If (FabsErrf% = 0) Then
    mnuBearbeitenInd(MENU_SF5).Enabled = True
Else
    mnuBearbeitenInd(MENU_SF5).Enabled = False
End If
cmdToolbar(12).Enabled = mnuBearbeitenInd(MENU_SF5).Enabled

mnuBearbeitenInd(MENU_F2).Enabled = Not (mnuBearbeitenInd(MENU_SF5).Enabled)
cmdToolbar(1).Enabled = mnuBearbeitenInd(MENU_F2).Enabled

With flxarbeit(0)
    AnzZeilen% = 0
    For i% = 0 To 1
        SumZeilen#(i%) = 0
    Next i%
    AktHerst$ = .TextMatrix(.row, 4)
    For i% = 1 To (.Rows - 1)
        If (.TextMatrix(i%, 4) = AktHerst$) Then
            AnzZeilen% = AnzZeilen% + 1
            SumZeilen#(0) = SumZeilen#(0) + xVal(.TextMatrix(i%, 8))
            SumZeilen#(1) = SumZeilen#(1) + xVal(.TextMatrix(i%, 10))
        End If
    Next i%
End With
With flxSummen
    .TextMatrix(1, 0) = Format(AnzZeilen%, "0")
    .TextMatrix(1, 1) = "Artikel"
    .TextMatrix(1, 2) = AktHerst$
    .TextMatrix(1, 4) = Format(SumZeilen#(0), "0.00")
    .TextMatrix(1, 5) = Format(SumZeilen#(1), "0.00")
End With
    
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
        ch$ = Left$(.TextMatrix(i%, 4), 1)
        If (ch$ = SearchLetter$) Then
            gef% = i%
            Exit For
        End If
    Next i%
    
    If (gef% < 0) Then
        For i% = 1 To (.row - 1)
            ch$ = Left$(.TextMatrix(i%, 4), 1)
            If (ch$ = SearchLetter$) Then
                gef% = i%
                Exit For
            End If
        Next i%
    End If
        
    If (gef% > 0) Then
'        Call HighlightZeile(True)
        .row = gef%
        .col = 0
        .ColSel = .Cols - 1
        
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
'        Call HighlightZeile
        Call ZeigeInfo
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
    .Height = .Height - .RowHeight(0)
    
    For i% = .Font.Size To 5 Step -1
        Font.Size = i%
        If (TextWidth(String(90, "X")) < .Width) Then
            Exit For
        End If
    Next i%
    .Font.Size = Font.Size

    Font.Bold = True
    
    .ColWidth(0) = TextWidth(String(8, "9"))
    .ColWidth(1) = 0
    .ColWidth(2) = TextWidth(String(6, "9"))
    .ColWidth(3) = TextWidth(String(3, "X"))
    For i% = 4 To 10
        .ColWidth(i%) = TextWidth(String(8, "9"))
    Next i%
    For i% = 11 To 15
        .ColWidth(i%) = 0
    Next i%
    .ColWidth(.Cols - 1) = wpara.FrmScrollHeight
    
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
    .ColWidth(1) = iColWidth%
    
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
    .Height = 2 * opBereich.ZeilenHoeheY + 90
    .Width = flxarbeit(0).Width

    .ColWidth(0) = flxarbeit(0).ColWidth(0)
    
    wi% = 0
    For i% = 1 To 3
        wi% = wi% + flxarbeit(0).ColWidth(i%)
    Next i%
    .ColWidth(1) = wi%
    .ColWidth(2) = flxarbeit(0).ColWidth(4)
    
    wi% = 0
    For i% = 5 To 6
        wi% = wi% + flxarbeit(0).ColWidth(i%)
    Next i%
    .ColWidth(3) = wi%
    
    wi% = 0
    For i% = 7 To 8
        wi% = wi% + flxarbeit(0).ColWidth(i%)
    Next i%
    .ColWidth(4) = wi%
    
    wi% = 0
    For i% = 9 To 10
        wi% = wi% + flxarbeit(0).ColWidth(i%)
    Next i%
    .ColWidth(5) = wi%
    
    .ColWidth(6) = flxarbeit(0).ColWidth(14)
    
    .FillStyle = flexFillRepeat
    .col = 0
    .row = .FixedRows
    .ColSel = .Cols - 1
    .RowSel = .Rows - 1
    .CellBackColor = vbWhite
    
    .col = 0
    .row = .FixedRows
    .ColSel = .Cols - 1
    .RowSel = .row
    .CellFontBold = True
    
    .col = 4
    .row = .FixedRows
    .ColSel = .col
    .RowSel = .Rows - 1
    .CellBackColor = RGB(190, 190, 190)
    
    .col = 5
    .row = .FixedRows
    .ColSel = .col
    .RowSel = .Rows - 1
    .CellBackColor = wpara.FarbeDunklerBereich
    
    .FillStyle = flexFillSingle
    
    .ColAlignment(0) = flexAlignRightCenter
    For i% = 1 To 2
        .ColAlignment(i%) = flexAlignLeftCenter
    Next i%
    For i% = 3 To (.Cols - 1)
        .ColAlignment(i%) = flexAlignRightCenter
    Next i%
    
    .GridLines = flexGridFlat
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
'        Call ToggleMerkzettelZeile
'        Call NaechsteMerkzettelZeile
    ElseIf (InStr("ABCDEFGHIJKLMNOPQRSTUVWXYZ", UCase(Chr$(KeyAscii))) > 0) Then
        Call SelectZeile(UCase(Chr$(KeyAscii)))
    End If
End If

Call DefErrPop
End Sub

Sub NaechsteTeurerZeile()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("NaechsteTeurerZeile")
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
    .col = 0
    .ColSel = .Cols - 1
End With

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
Dim aRow%, aCol%, rInd%, ZeilenWechsel%
Dim RkLaufNr&, lColor&
Dim h$, KalkText$, DirektWerte$
Static aRkLaufNr&, aFlexRow%

KeinRowColChange% = True
Call opBereich.HighlightZeile(NurNormalMachen)
KeinRowColChange% = False

'Call FormKurzInfo
'Call DefErrPop: Exit Sub
'
'ZeilenWechsel% = False
'
'With flxarbeit(0)
'    If (NurNormalMachen%) Then
'        .HighLight = flexHighlightNever
'        KeinRowColChange% = True
'
'        aRow% = .row
'        aCol% = .col
'
'        If (aFlexRow% < .Rows) Then
'            .FillStyle = flexFillRepeat
'            .row = aFlexRow%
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
'        RkLaufNr& = Val(.TextMatrix(.row, 3))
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
'            KeinRowColChange% = False
'
'            ZeilenWechsel% = True
'        End If
'
'    End If
'End With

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

'Function DruckeTeurersListe%()
''DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
'Call DefErrFnc("DruckeTeurersListe%")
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
'Dim i%, j%, k%, ret%, rInd%, y%, sp%(5), anz%, ind%, AktLief%, Erst%, AnzRetourArtikel%, Handle%
'Dim ZentrierX%, DruckerWechsel%, ErstZeile%
'Dim GesLagerwert#
'Dim tx$, h$, AktDruckerName$
'
'Dim AktLaufnr%, drucken%, Multi%, ze%, geb%, ListenTyp%, TuEs%, AnzVerfall%
'Dim Ungleich&, AltRecno&
'Dim Preis#
'Dim AktBeleg$, Key$, AltKey$, h2$, h3$, s$, jjmm$, Altjjmm$
'Dim LKUngleich$
'
'Call StartAnimation(Me, "Ausdruck wird erstellt ...")
'
'h$ = Me.Caption
'ind% = InStr(h$, ":")
'If (ind% > 0) Then
'    BezugTitel$ = Left$(h$, ind% - 1)
'    BezugKopfTxt$ = Mid$(h$, ind% + 1)
'End If
'
''''''''''''''''
'AnzDruckSpalten% = 11
'ReDim DruckSpalte(AnzDruckSpalten% - 1)
'
'With DruckSpalte(0)
'    .Titel = "PZN"
'    .TypStr = String$(7, "9")
'    .Ausrichtung = "L"
'End With
'With DruckSpalte(1)
'    .Titel = "A R T I K E L"
'    .TypStr = String$(25, "X")
'    .Ausrichtung = "L"
'End With
'With DruckSpalte(2)
'    'Menge
'    .Titel = ""
'    .TypStr = String$(6, "X")
'    .Ausrichtung = "R"
'End With
'With DruckSpalte(3)
'    'Meh
'    .Titel = ""
'    .TypStr = String$(5, "X")
'    .Ausrichtung = "L"
'End With
'
'If (TeurerModus% = 0) Then
'    With DruckSpalte(4)
'        'Wg
'        .Titel = "Wg"
'        .TypStr = String$(3, "X")
'        .Ausrichtung = "Z"
'    End With
'    With DruckSpalte(5)
'        'S
'        .Titel = "S"
'        .TypStr = String$(2, "X")
'        .Ausrichtung = "Z"
'    End With
'    With DruckSpalte(6)
'        'Rez
'        .Titel = "Rez"
'        .TypStr = String$(3, "X")
'        .Ausrichtung = "L"
'    End With
'    With DruckSpalte(7)
'        'Kas
'        .Titel = "Kas"
'        .TypStr = String$(3, "X")
'        .Ausrichtung = "L"
'    End With
'    With DruckSpalte(8)
'        'Aep
'        .Titel = "Aep"
'        .TypStr = String$(8, "9")
'        .Ausrichtung = "R"
'    End With
'    With DruckSpalte(9)
'        'Festbetr.
'        .Titel = flxarbeit(0).TextMatrix(0, 12)  ' "Festbetr."
'        .TypStr = String$(8, "9")
'        .Ausrichtung = "R"
'    End With
'    With DruckSpalte(10)
'        'Avp
'        .Titel = "Avp"
'        .TypStr = String$(8, "9")
'        .Ausrichtung = "R"
'    End With
'Else
'    With DruckSpalte(4)
'        'vBM
'        .Titel = "vBM"
'        .TypStr = String$(4, "9")
'        .Ausrichtung = "R"
'    End With
'    With DruckSpalte(5)
'        'BM
'        .Titel = "BM"
'        .TypStr = String$(4, "9")
'        .Ausrichtung = "R"
'    End With
'    With DruckSpalte(6)
'        'MM
'        .Titel = "MM"
'        .TypStr = String$(4, "9")
'        .Ausrichtung = "R"
'    End With
'    With DruckSpalte(7)
'        'l.Ldat
'        .Titel = "l.Ldat"
'        .TypStr = String$(8, "9")
'        .Ausrichtung = "R"
'    End With
'    With DruckSpalte(8)
'        'l.Lmenge
'        .Titel = "l.Lmenge"
'        .TypStr = String$(8, "9")
'        .Ausrichtung = "R"
'    End With
'    With DruckSpalte(9)
'        'Lief
'        .Titel = "Lief"
'        .TypStr = String$(4, "9")
'        .Ausrichtung = "R"
'    End With
'    With DruckSpalte(10)
'        'POS
'        .Titel = "POS"
'        .TypStr = String$(4, "9")
'        .Ausrichtung = "R"
'    End With
'End If
'
'Call InitDruckZeile(True)
'
'DruckSeite% = 0
'ze% = 0
'
'Erst% = True
'ErstZeile% = True
'Altjjmm$ = ""
'
'With flxarbeit(0)
'    For i% = 1 To (.Rows - 1)
'
'        If (ErstZeile%) Then
'            Call DruckBezugKopf
'            ErstZeile% = 0
'            ze% = 0
'        End If
'
'        h$ = ""
'        k% = 0
'
'
'        h$ = h$ + .TextMatrix(i%, 2) + vbTab
'        For j% = 4 To 6
'            h$ = h$ + .TextMatrix(i%, j%) + vbTab
'        Next j%
'
'        If (TeurerModus% = 0) Then
'            For j% = 7 To 13
'                h$ = h$ + .TextMatrix(i%, j%) + vbTab
'            Next j%
'        Else
'            For j% = 14 To 20
'                h$ = h$ + .TextMatrix(i%, j%) + vbTab
'            Next j%
'        End If
'
'        Call DruckZeile(h$)
'
'        ze% = ze% + 1
'        If (ze% Mod 3 = 0) Then
'            Printer.CurrentY = Printer.CurrentY + 60
'        End If
'
'        If (Printer.CurrentY > Printer.ScaleHeight - 1000) Then
'            Call DruckFuss
'            Call DruckBezugKopf
'            ze% = 0
'        End If
'    Next i%
'End With
'
'If (ErstZeile% = 0) Then
'    Call DruckFuss(False)
'    Printer.EndDoc
'End If
'
'Call StopAnimation(Me)
'
'DruckeTeurersListe% = Not (ErstZeile%)
'
'Call DefErrPop
'End Function

Sub HoleTeurerBilliger()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("HoleTeurerBilliger")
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
Dim i%, j%, pos%, sp1%, sp2%, sp3%, sp4%, DruckerSp%(10), flexGesamtBreite%, SizeOk%, ind%, PrintFontSize%
Dim spBreite%, hBreite%, hBreite2%, DruckDatei%, dtModus%, y%, ok%
Dim he&
Dim flexSpaltenBreite#, spSumme#, Ek#, EkAlt#, EkDiff#, VK#, VKalt#, sum#(1), dWert#
Dim header$, header2$, s$, h$, h2$, kz$, pzn$

h$ = VorabTaxeDir$ + "\teurer.txt"
If (Dir(h$) = "") Then
    h$ = TaxeDir$ + "\teurer.txt"
End If
DruckDatei% = FreeFile
Open h$ For Input As #DruckDatei%

With flxarbeit(0)
    .Redraw = False
    .Rows = .FixedRows

    Do While Not (EOF(DruckDatei%))
        Line Input #DruckDatei%, s$
        
        kz$ = Left$(s$, 1)
        
        ok% = 0
        If (KontrollenTyp% = 0) Then
            ok% = (kz$ = "+")
        Else
            ok% = (kz$ = "-")
        End If
        
        If (ok%) Then
            ind% = InStr(s$, "@")
            ok% = (ind% > 0)
        End If
        If (ok%) Then
            s$ = Mid$(s$, ind% + 1)
            s$ = s$ + "@"
            h$ = ""
            For i% = 0 To 11
                ind% = InStr(s$, "@")
                If (ind% > 0) Then
                    h2$ = Left$(s$, ind% - 1)
                    If (i% = 0) Then
                        pzn$ = h2$
                    ElseIf (i% = 5) Then
                        EkAlt# = xVal(h2$)
                    ElseIf (i% = 6) Then
                        Ek# = xVal(h2$)
                    ElseIf (i% = 10) Then
                        VKalt# = xVal(h2$)
                    ElseIf (i% = 11) Then
                        VK# = xVal(h2$)
                    End If
                    s$ = Mid$(s$, ind% + 1)
                    
                    If (i <= 6) Then
                        h$ = h$ + h2$ + vbTab
                    End If
                End If
            Next i%
            
            SQLStr$ = "SELECT * FROM Artikel WHERE PZN = " + pzn
        '    SQLStr = SQLStr + " AND LagerKz<>0"
            FabsErrf = Artikel.OpenRecordset(ArtikelRec, SQLStr)
            ArtikelRec.Close
            ok% = (FabsErrf% = 0)
        End If
        If (ok%) Then
'            ass.GetRecord (FabsRecno& + 1)
            
            EkDiff# = Ek# - EkAlt#
            h$ = h$ + Format(ass.poslag, "0") + vbTab
            
            dWert# = EkDiff# * ass.poslag
            sum#(0) = sum#(0) + dWert#
            h$ = h$ + Format(dWert#, "0.00") + vbTab
            
            h$ = h$ + Format(ass.bm, "0") + vbTab
            dWert# = EkDiff# * ass.bm
            sum#(1) = sum#(1) + dWert#
            h$ = h$ + Format(dWert#, "0.00") + vbTab
            
            h$ = h$ + Format$(9999999 - (Abs(EkDiff#) * ass.poslag), "0.00") + vbTab
            h$ = h$ + Format$(9999999 - (Abs(EkDiff#) * ass.bm), "0.00") + vbTab
            h$ = h$ + Format(VKalt#, "0.00") + vbTab
            h$ = h$ + Format(VK#, "0.00") + vbTab
            
            .AddItem h$
        End If
    Loop
    
    Close #DruckDatei%
    
    With flxSummen
        .TextMatrix(0, 0) = Format(flxarbeit(0).Rows - 1, "0")
        .TextMatrix(0, 1) = "Artikel"
        .TextMatrix(0, 2) = "Gesamt"
        .TextMatrix(0, 4) = Format(sum#(0), "0.00")
        .TextMatrix(0, 5) = Format(sum#(1), "0.00")
    End With
    
    If (.Rows = 1) Then
        .AddItem vbTab + "(leere Liste)"
    End If
    
    .FillStyle = flexFillRepeat
    .col = 7
    .row = .FixedRows
    .ColSel = .col + 1
    .RowSel = .Rows - 1
    .CellBackColor = RGB(190, 190, 190)
    
    .col = 9
    .row = .FixedRows
    .ColSel = .col + 1
    .RowSel = .Rows - 1
    .CellBackColor = wpara.FarbeDunklerBereich
    
    .FillStyle = flexFillSingle
    
    .Redraw = True
    .row = .FixedRows
    .col = 0
    .ColSel = .Cols - 1
    
    Call SortTeurerBilliger
End With

Call DefErrPop
End Sub

Sub SortTeurerBilliger()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("SortTeurerBilliger")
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
            h$ = .TextMatrix(i%, 12)
        ElseIf (KontrollenSort% = 1) Then
            h$ = .TextMatrix(i%, 1) + .TextMatrix(i%, 2) + .TextMatrix(i%, 3)
        ElseIf (KontrollenSort% = 2) Then
            h$ = .TextMatrix(i%, 4) + .TextMatrix(i%, 1) + .TextMatrix(i%, 2) + .TextMatrix(i%, 3)
        Else
            h$ = .TextMatrix(i%, 11)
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

h$ = ""
h$ = h$ + KontrollenTypStr$(KontrollenTyp%) + ", "
h$ = h$ + KontrollenSortStr$(KontrollenSort%)
Me.Caption = h$
    
Call DefErrPop
End Sub

Function DruckeTeurerBilliger%(Optional AktHerst$ = "")
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("DruckeTeurerBilliger%")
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
Dim i%, j%, k%, ind%, Erst%, ErstZeile%, ze%, Hochformat%, ok%
Dim GesLagerwert#
Dim tx$, h$, h2$, jjmm$, Altjjmm$, sErg$

h$ = Me.Caption
BezugTitel$ = h$

If (AktHerst$ <> "") Then
    ind% = InStr(h$, ",")
    If (ind% > 0) Then
        BezugTitel$ = Left$(h$, ind% - 1)
    End If
    
    BezugKopfTxt$ = AktHerst$
    h$ = AktHerst$
    sErg$ = Matchcode(1, h$, h$, False, True, True)
    If (sErg$ <> "") Then
        BezugKopfTxt$ = ""
        
        If (LieferantenDbOk) Then
            SQLStr$ = "SELECT * FROM Lieferanten WHERE LiefNr =" + Str$(Val(sErg$))
            LieferantenRec.Open SQLStr, Lieferanten.ActiveConn
            If (LieferantenRec.RecordCount <> 0) Then
                For i% = 1 To 4
                    h = Trim(CheckNullStr(LieferantenRec.Fields("Name" + CStr(i))))
                    If (h$ <> "") Then
                        BezugKopfTxt$ = BezugKopfTxt$ + h$ + vbCrLf
                    End If
                Next i%
            End If
            LieferantenRec.Close
        Else
            lif.GetRecord (Val(sErg$) + 1)
            For i% = 1 To 4
                h$ = Trim(lif.Name(i% - 1))
                If (h$ <> "") Then
                    BezugKopfTxt$ = BezugKopfTxt$ + h$ + vbCrLf
                End If
            Next i%
        End If
    Else
    End If
Else
    ind% = InStr(h$, " ")
    If (ind% > 0) Then
        BezugTitel$ = Left$(h$, ind% - 1)
    End If
    BezugKopfTxt$ = Mid$(h$, ind% + 1)
End If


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


'''''''''''''''
AnzDruckSpalten% = 11
ReDim DruckSpalte(AnzDruckSpalten% - 1)

With DruckSpalte(0)
    .Titel = "PZN"
    .TypStr = String$(8, "9")
    .Ausrichtung = "L"
End With
With DruckSpalte(1)
    .Titel = "A R T I K E L"
    .TypStr = String$(25, "X")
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
With DruckSpalte(4)
    'Herst
    .Titel = "Herst"
    .TypStr = String$(6, "X")
    .Ausrichtung = "L"
End With
For i% = 5 To 10
    With DruckSpalte(i%)
        .Titel = flxarbeit(0).TextMatrix(0, i%)
        .TypStr = String$(9, "9")
        .Ausrichtung = "R"
    End With
Next i%
'If (AktHerst$ <> "") Then
'    AnzDruckSpalten% = 10
'End If
With DruckSpalte(9)
    .Titel = "VkAlt"
End With
With DruckSpalte(10)
    .Titel = "VkNeu"
End With

Call InitDruckZeile(True)

'If (DruckAusDatei%) Then
'    DruckeVerfallListe% = DruckeVerfallListeAusDATEI%
'Else
    AnzZeilen% = 0
    For i% = 0 To 1
        SumZeilen#(i%) = 0#
    Next i%
    
    DruckSeite% = 0
    ze% = 0
                
    Erst% = True
    ErstZeile% = True
    
    With flxarbeit(0)
        For i% = 1 To (.Rows - 1)
            If (AktHerst$ = "") Or (.TextMatrix(i%, 4) = AktHerst$) Then
                If (ErstZeile%) Then
                    Call DruckBezugKopf
                    ErstZeile% = 0
                    ze% = 0
                End If
                
                AnzZeilen% = AnzZeilen% + 1
                SumZeilen#(0) = SumZeilen#(0) + xVal(.TextMatrix(i%, 8))
                SumZeilen#(1) = SumZeilen#(1) + xVal(.TextMatrix(i%, 10))
                
                h$ = ""
'                For j% = 0 To (AnzDruckSpalten% - 1)
'                    h2$ = .TextMatrix(i%, j%)
'                    h$ = h$ + h2$ + vbTab
'                Next j%
                For j% = 0 To (AnzDruckSpalten% - 3)
                    h2$ = .TextMatrix(i%, j%)
                    h$ = h$ + h2$ + vbTab
                Next j%
                For j% = 13 To 14
                    h2$ = .TextMatrix(i%, j%)
                    h$ = h$ + h2$ + vbTab
                Next j%
                
                Call DruckZeile(h$)
                
                ze% = ze% + 1
                If (ze% Mod 3 = 0) Then
                    Printer.CurrentY = Printer.CurrentY + 60
                End If
                        
                If (Printer.CurrentY > Printer.ScaleHeight - 1000) Then
                    Call DruckFuss
                    Call DruckBezugKopf
                    ze% = 0
                End If
            End If
        Next i%
    End With
        
    Call DruckSumTeurerBilliger

    If (ErstZeile% = 0) Then
    '    Call DruckBezugSumme
        Call DruckFuss(False)
        Printer.EndDoc
    End If

    DruckeTeurerBilliger% = Not (ErstZeile%)
'End If
                
Call StopAnimation(Me)

Call DefErrPop
End Function

Sub DruckSumTeurerBilliger()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("DruckSumTeurerBilliger")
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

'    With flxSummen
'        h$ = .TextMatrix(0, 0) + vbTab
'        For i% = 1 To 7
'            h$ = h$ + vbTab
'        Next i%
'        For i% = 1 To (.Cols - 1)
'            h$ = h$ + .TextMatrix(0, i%) + vbTab
'        Next i%
'    End With
'    For i% = 1 To (.Cols - 1)
'        h$ = h$ + .TextMatrix(0, i%) + vbTab
'    Next i%
    
    h$ = Format(AnzZeilen%, "0") + " Artikel" + vbTab
    For i% = 1 To 7
        h$ = h$ + vbTab
    Next i%
    h$ = h$ + Format(SumZeilen#(0), "0.00") + vbTab
    h$ = h$ + vbTab
'    h$ = h$ + Format(SumZeilen#(1), "0.00") + vbTab
    h$ = h$ + vbTab
    
    Call DruckZeile(h$)
    
    .Font.Bold = False
End With

Call DefErrPop
End Sub

'Sub DirektBezugAusdruck(Optional ManuellDruck% = True)
''DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
'Call DefErrFnc("DirektBezugAusdruck")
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
'Dim i%, j%, k%, ret%, rInd%, Y%, sp%(5), anz%, ind%, AktLief%, Erst%, AnzRetourArtikel%, Handle%
'Dim ZentrierX%, DruckerWechsel%
'Dim RetourWert#
'Dim tx$, h$, AktDruckerName$
'
'AktLief% = Lieferant%
'
'On Error Resume Next
'FaxDruckFussHoehe% = 45
'FaxDruckKopfTxt$ = ""
'Handle% = FreeFile
'Open "\user\text\retour1.txt" For Input As #Handle%
'If (Err = 0) Then
'    Do While Not (EOF(Handle%))
'        Line Input #Handle%, h$
'        If (FaxDruckKopfTxt$ <> "") Then FaxDruckKopfTxt$ = FaxDruckKopfTxt$ + vbCrLf
'        FaxDruckKopfTxt$ = FaxDruckKopfTxt$ + h$
'    Loop
'    Close #Handle%
'    Call OemToChar(FaxDruckKopfTxt$, FaxDruckKopfTxt$)
'Else
'    FaxDruckKopfTxt$ = para.Fistam(0) + vbCrLf + para.Fistam(1)
'End If
'On Error GoTo DefErr
'
'AnzDruckSpalten% = 11
'ReDim DruckSpalte(AnzDruckSpalten% - 1)
'
'With DruckSpalte(0)
'    .Titel = "P Z N"
'    .TypStr = String$(7, "9")
'    .Ausrichtung = "L"
'End With
'With DruckSpalte(1)
'    .Titel = "A R T I K E L"
'    .TypStr = String$(25, "X")  '28
'    .Ausrichtung = "L"
'End With
'With DruckSpalte(2)
'    .Titel = ""
'    .TypStr = String$(6, "X")
'    .Ausrichtung = "R"
'End With
'With DruckSpalte(3)
'    .Titel = ""
'    .TypStr = String$(5, "X")
'    .Ausrichtung = "L"
'End With
'With DruckSpalte(4)
'    .Titel = "A E P"
'    .TypStr = "99999.99"
'    .Ausrichtung = "R"
'End With
'With DruckSpalte(5)
'    .Titel = "B M"
'    .TypStr = String$(5, "9")
'    .Ausrichtung = "R"
'End With
'With DruckSpalte(6)
'    .Titel = "N R"
'    .TypStr = String$(5, "9")
'    .Ausrichtung = "R"
'End With
'With DruckSpalte(7)
'    .Titel = "Z R"
'    .TypStr = "99.99"
'    .Ausrichtung = "R"
'End With
'With DruckSpalte(8)
'    .Titel = "AngAEP"
'    .TypStr = "99999.99"
'    .Ausrichtung = "R"
'End With
'With DruckSpalte(9)
'    .Titel = "FR"
'    .TypStr = "999"
'    .Ausrichtung = "R"
'End With
'With DruckSpalte(10)
'    .Titel = "Wert"
'    .TypStr = "99999.99"
'    .Ausrichtung = "R"
'End With
'
'Call InitDruckZeile(True)
'
'For k% = 0 To 1
'    DruckSeite% = 0
'    AnzFaxDruckArtikel% = 0
'    AnzFaxDruckPackungen% = 0
'    FaxDruckWert# = 0#
'    FaxDruckWert2# = 0#
'    Call FaxDruckKopf(AktLief%, k%)
'
'    anz% = .ListCount
'    For i% = 1 To anz%
'        .ListIndex = i% - 1
'        h$ = .text + vbTab
'
'        ' nur wenn BM>0
'        If (InStr(h$, vbTab + "0" + vbTab) = 0) Then
'            ind% = InStr(h$, Chr$(10))
'            If (ind% > 0) Then
'                h$ = Mid$(h$, ind% + 1) + Left$(h$, ind% - 1) + vbTab
'            End If
'
'            Call FaxDruckZeile(h$)
'        End If
'
'        If (Printer.CurrentY > Printer.ScaleHeight - FaxDruckFussHoehe%) Then
'            Call FaxDruckFuss
'            Call FaxDruckKopf(AktLief%, k%)
'        End If
'    Next i%
'
'    Call FaxDruckSumme(k%)
'    Call FaxDruckFuss(False)
'    Printer.EndDoc
'Next k%
'
'Call DefErrPop
'End Sub
'
'Sub FaxDruckKopf(Lief%, Optional IstKopie% = 0)
''DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
'Call DefErrFnc("FaxDruckKopf")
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
'Dim l&, he&, i%, pos%, x%, Y%, GesBreite&
'Dim h$, heute$, SeitenNr$, header$
'
'header$ = "Bestellung"
'
'heute$ = Format(Day(Date), "00") + "-"
'heute$ = heute$ + Format(Month(Date), "00") + "-"
'heute$ = heute$ + Format(Year(Date), "0000")
''heute$ = heute$ + " " + Left$(Time$, 5)
'
'With Printer
'
'    .CurrentX = 0: .CurrentY = 0
'    .Font.Size = 11
'    Printer.Print FaxDruckKopfTxt$
'    Y% = .CurrentY
'    Printer.Line (0, Y%)-(.ScaleWidth, Y%)
'    .CurrentX = 0
'    .CurrentY = .CurrentY + 300
'    .Font.Size = 14
'
'    DruckSeite% = DruckSeite% + 1
'
'    If (lifzus.DirektBestFaxKz) Then
'        h$ = "Per Fax an " + Trim(lifzus.DirektBestFax)
'        l& = .TextWidth(h$)
'        .CurrentX = .ScaleWidth - l& - 10
'        Printer.Print h$;
'        .CurrentX = 0
'    End If
'
'    lif.GetRecord (Lief% + 1)
'    For i% = 0 To 3
'        h$ = RTrim$(lif.Name(i%))
'        Printer.Print h$
'        If (i% = 1) Or (i% = 3) Then Printer.Print
'    Next i%
'    h$ = RTrim$(lif.kurz)
'    Printer.Print h$ + "  (" + Mid$(Str$(Lief%), 2) + ")"
'    .Font.Size = 11
'    Printer.Print
'
'    .Font.Size = 18
'
'    Y% = .CurrentY
'    If (IstKopie%) Then
'        .CurrentX = 0
'        .CurrentY = Y% + 400
'        Printer.Print "KOPIE";
'    End If
'
'    l& = .TextWidth(header$)
'    he& = .TextHeight("A")
'    .CurrentX = (.ScaleWidth - l&) / 2
'    .CurrentY = Y% + 400
'    Printer.Print header$;
'
'    l& = .TextWidth(heute$)
'    .CurrentX = .ScaleWidth - l& - 10
'    Printer.Print heute$
'
'    Printer.Print
'    .Font.Size = DruckFontSize%
'    Printer.Print
'    Printer.Print
'
'    For i% = 0 To (AnzDruckSpalten% - 1)
'        h$ = RTrim(DruckSpalte(i%).Titel)
'        If (DruckSpalte(i%).Ausrichtung = "L") Then
'            x% = DruckSpalte(i%).StartX
'        Else
'            x% = DruckSpalte(i%).StartX + DruckSpalte(i%).BreiteX - Printer.TextWidth(h$)
'        End If
'        .CurrentX = x%
'        Printer.Print h$;
'    Next i%
'
'    Printer.Print " "
'
'    Y% = Printer.CurrentY
'    GesBreite& = DruckSpalte(AnzDruckSpalten% - 1).StartX + DruckSpalte(AnzDruckSpalten% - 1).BreiteX
'    Printer.Line (DruckSpalte(0).StartX, Y%)-(GesBreite&, Y%)
'
'    Y% = Printer.CurrentY
'    Printer.CurrentY = Y% + 30
'
'End With
'
'Call DefErrPop
'End Sub
'
'Sub FaxDruckFuss(Optional NewPage% = True)
''DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
'Call DefErrFnc("FaxDruckFuss")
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
'Dim Y%
'Dim h$
'
'With Printer
'    .Font.Bold = False
'    .Font.Size = 11
'
'    h$ = "Seite" + Str$(DruckSeite%)
'
'    .CurrentX = (.ScaleWidth - .TextWidth(h$)) / 2
'    .CurrentY = .ScaleHeight - .TextHeight(h$)
'    Printer.Print h$
'
'    If (FaxDruckFussTxt$ <> "") Then
'        .CurrentX = 0
'        .CurrentY = .CurrentY - (FaxDruckFussHoehe% - 567)
'        Printer.Print FaxDruckFussTxt$;
'    End If
'
'    If (NewPage% = True) Then .NewPage
'End With
'
'Call DefErrPop
'End Sub
'
'Sub FaxDruckZeile(ZeilenText$)
''DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
'Call DefErrFnc("FaxDruckZeile")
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
'Dim i%, ind%, x%
'Dim h$, tx$
'
'h$ = ZeilenText$
'
'For i% = 0 To (AnzDruckSpalten% - 1)
'    ind% = InStr(h$, vbTab)
'    tx$ = Left$(h$, ind% - 1)
'    h$ = Mid$(h$, ind% + 1)
'
'    If (tx$ = Chr$(214)) Then
'        Printer.Font.Name = "Symbol"
'    End If
'
'    If (DruckSpalte(i%).Ausrichtung = "L") Then
'        x% = DruckSpalte(i%).StartX
'    Else
'        x% = DruckSpalte(i%).StartX + DruckSpalte(i%).BreiteX - Printer.TextWidth(tx$)
'    End If
'    Printer.CurrentX = x%
'    Printer.Print tx$;
'
'    If (tx$ = Chr$(214)) Then
'        Printer.Font.Name = "Arial"
'    End If
'
'    If (i% = (AnzDruckSpalten% - 1)) Then
'        FaxDruckWert# = FaxDruckWert# + CDbl(tx$)
'    End If
'Next i%
'Printer.Print " "
'
'AnzFaxDruckArtikel% = AnzFaxDruckArtikel% + 1
'
'ind% = InStr(h$, vbTab)
'tx$ = Left$(h$, ind% - 1)
'h$ = Mid$(h$, ind% + 1)
'FaxDruckWert2# = FaxDruckWert2# + CDbl(tx$)
'
'ind% = InStr(h$, vbTab)
'tx$ = Left$(h$, ind% - 1)
'h$ = Mid$(h$, ind% + 1)
'AnzFaxDruckPackungen% = AnzFaxDruckPackungen% + Val(tx$)
'
'Call DefErrPop
'End Sub
'
'Sub FaxDruckSumme(Optional IstKopie% = 0)
''DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
'Call DefErrFnc("FaxDruckSumme")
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
'Dim x%, Y%, GesBreite&, tx$
'
'
'Y% = Printer.CurrentY
'GesBreite& = DruckSpalte(AnzDruckSpalten% - 1).StartX + DruckSpalte(AnzDruckSpalten% - 1).BreiteX
'Printer.Line (DruckSpalte(0).StartX, Y%)-(GesBreite&, Y%)
'
'Y% = Printer.CurrentY
'Printer.CurrentY = Y% + 30
'
'Printer.CurrentX = DruckSpalte(1).StartX
'Printer.Print Format(AnzFaxDruckArtikel%, "0") + " Position(en) / " + Format(AnzFaxDruckPackungen%, "0") + " Packung(en)";
'tx$ = Format(FaxDruckWert#, "0.00")     'MarkWert#
'Printer.CurrentX = GesBreite& - Printer.TextWidth(tx$)
'Printer.Print tx$;
'Printer.Print " "
'
'If (FaxDruckWert# <> FaxDruckWert2#) Then
'    Printer.CurrentX = DruckSpalte(7).StartX
'    Printer.Print "-" + Str$(DirektBezugFaktRabatt#) + "% Fakt.Rabatt";
'    tx$ = Format(FaxDruckWert2# - FaxDruckWert#, "0.00")
'    Printer.CurrentX = GesBreite& - Printer.TextWidth(tx$)
'    Printer.Print tx$;
'    Printer.Print " "
'
'    Y% = Printer.CurrentY
'    Printer.Line (DruckSpalte(10).StartX, Y%)-(GesBreite&, Y%)
'    Y% = Printer.CurrentY
'    Printer.CurrentY = Y% + 30
'    tx$ = Format(FaxDruckWert2#, "0.00")
'    Printer.CurrentX = GesBreite& - Printer.TextWidth(tx$)
'    Printer.Print tx$;
'    Printer.Print " "
'End If
'
'Printer.Print " "
'Printer.Print " "
'x% = Printer.TextWidth("Valutastellung:") + 1500
'If (DirektBezugValutaStellung% > 0) Then
'    Printer.Print " "
'    Printer.Print "Valutastellung:";
'    tx$ = Format(DirektBezugValutaStellung%, "0")
'    Printer.CurrentX = x% - Printer.TextWidth(tx$)
'    Printer.Print tx$ + " Tage"
'End If
'
'If (IstKopie%) And (BestellAnzeige% = 2) Then
'    Printer.FontBold = True
'    If (DirektNrWert# > 0) Then
'        Printer.Print " "
'        Printer.Print "Wert NR:";
'        tx$ = Format(DirektNrWert#, "0.00")
'        Printer.CurrentX = x% - Printer.TextWidth(tx$)
'        Printer.Print tx$
'    End If
'
'    Printer.Print " "
'    Printer.Print "Bewertung:";
'    tx$ = Format(DirektBewertung#, "0.00")
'    Printer.CurrentX = x% - Printer.TextWidth(tx$)
'    Printer.Print tx$
'    Printer.FontBold = False
'End If
'
'Printer.Print " "
'Printer.Print " "
'tx$ = "(AEP .. TaxeAep, ZR .. ZeilenRabatt, AngAEP .. AngebotsAep, FR .. mit FakturenRabatt, "
'tx$ = tx$ + "Wert .. Zeilenwert)"
'Printer.Print tx$
'
'Call DefErrPop
'End Sub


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




