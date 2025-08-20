VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "msflxgrd.ocx"
Object = "{6B7E6392-850A-101B-AFC0-4210102A8DA7}#1.3#0"; "COMCTL32.OCX"
Object = "{FE0065C0-1B7B-11CF-9D53-00AA003C9CB6}#1.1#0"; "COMCT232.OCX"
Begin VB.Form frmSonderPr 
   BorderStyle     =   1  'Fest Einfach
   Caption         =   "Matchcode - Auswahl"
   ClientHeight    =   9300
   ClientLeft      =   240
   ClientTop       =   630
   ClientWidth     =   15000
   Icon            =   "SonderPr.frx":0000
   KeyPreview      =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   9300
   ScaleWidth      =   15000
   WindowState     =   2  'Maximiert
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
      Left            =   13320
      ScaleHeight     =   360
      ScaleWidth      =   1095
      TabIndex        =   20
      TabStop         =   0   'False
      Top             =   120
      Visible         =   0   'False
      Width           =   1095
   End
   Begin VB.PictureBox picTemp 
      Height          =   375
      Left            =   13440
      ScaleHeight     =   315
      ScaleWidth      =   915
      TabIndex        =   19
      TabStop         =   0   'False
      Top             =   2400
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.CommandButton cmdDatei 
      Height          =   375
      Index           =   0
      Left            =   9360
      TabIndex        =   18
      TabStop         =   0   'False
      Top             =   0
      Width           =   735
   End
   Begin VB.PictureBox picAnimationBack 
      Appearance      =   0  '2D
      BackColor       =   &H80000018&
      ForeColor       =   &H80000008&
      Height          =   2040
      Left            =   5520
      ScaleHeight     =   2010
      ScaleWidth      =   4065
      TabIndex        =   13
      Top             =   3960
      Visible         =   0   'False
      Width           =   4095
      Begin ComCtl2.Animation aniAnimation 
         Height          =   1095
         Left            =   2280
         TabIndex        =   14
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
         Left            =   240
         TabIndex        =   15
         Top             =   180
         Width           =   5355
      End
   End
   Begin VB.ListBox lstSortierung 
      Height          =   255
      Left            =   2760
      Sorted          =   -1  'True
      TabIndex        =   10
      Top             =   0
      Visible         =   0   'False
      Width           =   855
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
      Left            =   4320
      ScaleHeight     =   465
      ScaleWidth      =   825
      TabIndex        =   9
      Top             =   120
      Visible         =   0   'False
      Width           =   855
   End
   Begin VB.PictureBox picSave 
      Height          =   1095
      Left            =   10680
      ScaleHeight     =   1035
      ScaleWidth      =   915
      TabIndex        =   8
      Top             =   -240
      Width           =   975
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
      Left            =   7200
      ScaleHeight     =   360
      ScaleWidth      =   1095
      TabIndex        =   6
      TabStop         =   0   'False
      Top             =   0
      Visible         =   0   'False
      Width           =   1095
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
         TabIndex        =   7
         TabStop         =   0   'False
         Top             =   120
         Width           =   495
      End
   End
   Begin VB.PictureBox picBack 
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
      Height          =   8160
      Index           =   0
      Left            =   0
      ScaleHeight     =   8160
      ScaleWidth      =   12855
      TabIndex        =   3
      TabStop         =   0   'False
      Top             =   360
      Width           =   12855
      Begin VB.Timer tmrStart 
         Interval        =   100
         Left            =   11040
         Top             =   6480
      End
      Begin VB.CommandButton cmdOk 
         Caption         =   "OK"
         Default         =   -1  'True
         Height          =   450
         Index           =   0
         Left            =   10320
         TabIndex        =   1
         TabStop         =   0   'False
         Top             =   5880
         Width           =   1200
      End
      Begin VB.CommandButton cmdEsc 
         Cancel          =   -1  'True
         Caption         =   "ESC"
         Height          =   450
         Index           =   0
         Left            =   10200
         TabIndex        =   2
         TabStop         =   0   'False
         Top             =   5280
         Width           =   1200
      End
      Begin MSFlexGridLib.MSFlexGrid flxInfoZusatz 
         Height          =   420
         Index           =   0
         Left            =   9960
         TabIndex        =   11
         TabStop         =   0   'False
         Top             =   1800
         Width           =   1680
         _ExtentX        =   2963
         _ExtentY        =   741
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
      Begin MSFlexGridLib.MSFlexGrid flxInfo 
         Height          =   540
         Index           =   0
         Left            =   9720
         TabIndex        =   0
         Top             =   1080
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
      Begin MSFlexGridLib.MSFlexGrid flxarbeit 
         Height          =   600
         Index           =   0
         Left            =   9960
         TabIndex        =   12
         Top             =   240
         Width           =   1680
         _ExtentX        =   2963
         _ExtentY        =   1058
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
      Begin VB.Label lblAnzahl 
         Caption         =   "Nr#"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Index           =   0
         Left            =   0
         TabIndex        =   17
         Top             =   0
         Width           =   615
      End
      Begin VB.Label lblAnzahlWert 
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
         Left            =   480
         TabIndex        =   16
         Top             =   0
         Width           =   615
      End
      Begin VB.Label lblArbeit 
         Alignment       =   2  'Zentriert
         Caption         =   "Manuelles Erfassen"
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
         Left            =   120
         TabIndex        =   5
         Top             =   240
         Width           =   1815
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
         Left            =   120
         TabIndex        =   4
         Top             =   270
         Width           =   1935
      End
   End
   Begin ComctlLib.ImageList imgToolbar 
      Index           =   2
      Left            =   13920
      Top             =   600
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      MaskColor       =   12632256
      _Version        =   327682
   End
   Begin ComctlLib.ImageList imgToolbar 
      Index           =   4
      Left            =   13920
      Top             =   1800
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      MaskColor       =   12632256
      _Version        =   327682
   End
   Begin ComctlLib.ImageList imgToolbar 
      Index           =   3
      Left            =   13920
      Top             =   1200
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      MaskColor       =   12632256
      _Version        =   327682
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
            Picture         =   "SonderPr.frx":014A
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "SonderPr.frx":025C
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "SonderPr.frx":04EE
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "SonderPr.frx":0600
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "SonderPr.frx":0712
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "SonderPr.frx":09A4
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "SonderPr.frx":0C36
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "SonderPr.frx":0D48
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "SonderPr.frx":1062
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "SonderPr.frx":12F4
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "SonderPr.frx":160E
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "SonderPr.frx":1720
            Key             =   ""
         EndProperty
         BeginProperty ListImage13 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "SonderPr.frx":1A3A
            Key             =   ""
         EndProperty
         BeginProperty ListImage14 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "SonderPr.frx":1CCC
            Key             =   ""
         EndProperty
         BeginProperty ListImage15 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "SonderPr.frx":1F5E
            Key             =   ""
         EndProperty
         BeginProperty ListImage16 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "SonderPr.frx":21F0
            Key             =   ""
         EndProperty
         BeginProperty ListImage17 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "SonderPr.frx":2302
            Key             =   ""
         EndProperty
         BeginProperty ListImage18 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "SonderPr.frx":2414
            Key             =   ""
         EndProperty
         BeginProperty ListImage19 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "SonderPr.frx":2526
            Key             =   ""
         EndProperty
         BeginProperty ListImage20 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "SonderPr.frx":27B8
            Key             =   ""
         EndProperty
         BeginProperty ListImage21 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "SonderPr.frx":28CA
            Key             =   ""
         EndProperty
         BeginProperty ListImage22 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "SonderPr.frx":2B5C
            Key             =   ""
         EndProperty
         BeginProperty ListImage23 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "SonderPr.frx":2E76
            Key             =   ""
         EndProperty
         BeginProperty ListImage24 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "SonderPr.frx":3190
            Key             =   ""
         EndProperty
         BeginProperty ListImage25 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "SonderPr.frx":34AA
            Key             =   ""
         EndProperty
      EndProperty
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
            Picture         =   "SonderPr.frx":37C4
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "SonderPr.frx":3A56
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "SonderPr.frx":3D70
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "SonderPr.frx":408A
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "SonderPr.frx":419C
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "SonderPr.frx":442E
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "SonderPr.frx":4748
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "SonderPr.frx":485A
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "SonderPr.frx":4B74
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "SonderPr.frx":4E06
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "SonderPr.frx":5120
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "SonderPr.frx":53B2
            Key             =   ""
         EndProperty
         BeginProperty ListImage13 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "SonderPr.frx":56CC
            Key             =   ""
         EndProperty
         BeginProperty ListImage14 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "SonderPr.frx":595E
            Key             =   ""
         EndProperty
         BeginProperty ListImage15 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "SonderPr.frx":5BF0
            Key             =   ""
         EndProperty
         BeginProperty ListImage16 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "SonderPr.frx":5E82
            Key             =   ""
         EndProperty
         BeginProperty ListImage17 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "SonderPr.frx":6114
            Key             =   ""
         EndProperty
         BeginProperty ListImage18 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "SonderPr.frx":63A6
            Key             =   ""
         EndProperty
         BeginProperty ListImage19 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "SonderPr.frx":6638
            Key             =   ""
         EndProperty
         BeginProperty ListImage20 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "SonderPr.frx":68CA
            Key             =   ""
         EndProperty
         BeginProperty ListImage21 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "SonderPr.frx":6B5C
            Key             =   ""
         EndProperty
         BeginProperty ListImage22 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "SonderPr.frx":6DEE
            Key             =   ""
         EndProperty
         BeginProperty ListImage23 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "SonderPr.frx":7108
            Key             =   ""
         EndProperty
         BeginProperty ListImage24 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "SonderPr.frx":7422
            Key             =   ""
         EndProperty
         BeginProperty ListImage25 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "SonderPr.frx":773C
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin VB.Menu mnuDatei 
      Caption         =   "&Datei"
      Begin VB.Menu mnuDateiInd 
         Caption         =   "&SonderPreise"
         Index           =   0
      End
      Begin VB.Menu mnuDummy7 
         Caption         =   "-"
      End
      Begin VB.Menu mnuBeenden 
         Caption         =   "&Beenden"
      End
   End
   Begin VB.Menu mnuBearbeiten 
      Caption         =   "&Bearbeiten"
      Begin VB.Menu mnuBearbeitenInd 
         Caption         =   "Er&fassen"
         Index           =   0
         Shortcut        =   {F2}
      End
      Begin VB.Menu mnuBearbeitenInd 
         Caption         =   ""
         Enabled         =   0   'False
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
         Caption         =   ""
         Enabled         =   0   'False
         Index           =   5
         Shortcut        =   {F7}
      End
      Begin VB.Menu mnuBearbeitenInd 
         Caption         =   "&Infotext"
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
         Caption         =   "&Bestell-Status"
         Index           =   9
         Shortcut        =   +{F2}
      End
      Begin VB.Menu mnuBearbeitenInd 
         Caption         =   ""
         Enabled         =   0   'False
         Index           =   10
         Shortcut        =   +{F3}
      End
      Begin VB.Menu mnuBearbeitenInd 
         Caption         =   "&Lagerbewegungen"
         Index           =   11
         Shortcut        =   +{F4}
      End
      Begin VB.Menu mnuBearbeitenInd 
         Caption         =   "&Statistik"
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
         Caption         =   "Neues 'GültigBis'-Datum"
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
      Begin VB.Menu mnuDummy 
         Caption         =   "-"
         Index           =   0
      End
      Begin VB.Menu mnuBearbeitenLayout 
         Caption         =   "La&yout editieren"
      End
      Begin VB.Menu mnuDummy5 
         Caption         =   "-"
      End
      Begin VB.Menu mnuBearbeitenZusatz 
         Caption         =   "Sonstige F&unktionen"
         Index           =   0
         Begin VB.Menu mnuBearbeitenZusatzInd 
            Caption         =   ""
            Index           =   0
         End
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
      Begin VB.Menu mnuDummy3 
         Caption         =   "-"
         Index           =   0
      End
      Begin VB.Menu mnuZusatzInfo 
         Caption         =   "Artikel-S&tatistik"
      End
   End
End
Attribute VB_Name = "frmSonderPr"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Const INI_SECTION = "SonderPreise"
Const INFO_SECTION = "Infobereich SonderPreise"
Const ARBEIT_SECTION = "Arbeitsbereich SonderPreise"

Const SONDERPR_DB = "SONDERPR.MDB"

'Private Type DosSonderPreisType
'  pzn As String * 7
'  abDat As String * 2
'  bisDat As String * 2
'  Preis As Double
'  Auswahl As String * 20
'End Type
'Dim DosSonderPr As DosSonderPreisType

Dim WithEvents opToolbar As clsToolbar
Attribute opToolbar.VB_VarHelpID = -1
Dim opBereich As clsOpBereiche
Dim InfoMain As clsInfoBereich
'Dim ArbeitMain As clsArbeitBereich

'Dim SonderPrDB As Database
'Dim SonderPrRec As Recordset
'Dim SonderPrBookmarks() As Variant

Dim HochfahrenAktiv%

Dim ArtikelStatistik%

Dim ProgrammModus%

Dim FabsErrf%
Dim FabsRecno&

Dim INI_DATEI As String

Dim KeinRowColChange%

'''''''''''''''''''''''
Dim AnzLblAnzahl%

Private Const DefErrModul = "SonderPr.FRM"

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
Dim i%, ind%, erg%
Dim lColor&
Dim h$

KeinRowColChange% = True
Call opBereich.WechselModus(NeuerModus)
KeinRowColChange% = False

opToolbar.ShowToolbar
ProgrammModus% = NeuerModus%

'KeinRowColChange% = True
'Select Case NeuerModus%
'    Case 0
'        mnuDatei.Enabled = True
'        mnuBearbeiten.Enabled = True
'        mnuAnsicht.Enabled = True
'
'        mnuBearbeitenInd(MENU_F2).Enabled = True
'        mnuBearbeitenInd(MENU_F3).Enabled = False
'        mnuBearbeitenInd(MENU_F4).Enabled = False
'        mnuBearbeitenInd(MENU_F5).Enabled = True
'        mnuBearbeitenInd(MENU_F6).Enabled = True 'false
'        mnuBearbeitenInd(MENU_F7).Enabled = False
'        mnuBearbeitenInd(MENU_F8).Enabled = False
'        mnuBearbeitenInd(MENU_F9).Enabled = True
'        mnuBearbeitenInd(MENU_SF2).Enabled = False
'        mnuBearbeitenInd(MENU_SF3).Enabled = True
'        mnuBearbeitenInd(MENU_SF4).Enabled = True
'        mnuBearbeitenInd(MENU_SF5).Enabled = False
'        mnuBearbeitenInd(MENU_SF6).Enabled = False
'        mnuBearbeitenInd(MENU_SF7).Enabled = False
'        mnuBearbeitenInd(MENU_SF8).Enabled = False
'
'        mnuBearbeitenLayout.Checked = False
'
'        cmdOk(0).Default = True
'        cmdEsc(0).Cancel = True
'
'        With flxarbeit(0)
'            .SelectionMode = flexSelectionFree
''            .col = 0
''            .ColSel = .Cols - 1
'
'            If (para.Newline) Then
'                If (.SelectionMode = flexSelectionByRow) Then
'                    lColor = RGB(232, 217, 172)
'                Else
'                    lColor = RGB(135, 61, 52)
'                End If
'            Else
'                lColor = vbHighlight
'            End If
'            .BackColorSel = lColor
'        End With
'        flxInfo(0).BackColorSel = lColor
'
'        flxInfo(0).Enabled = False
'
'        h$ = Me.Caption
'        ind% = InStr(h$, " (EDITIER-MODUS)")
'        If (ind% > 0) Then h$ = Left$(h$, ind% - 1)
'        Me.Caption = h$
'
'    Case 1
'        mnuDatei.Enabled = False
'        mnuBearbeiten.Enabled = True
'        mnuAnsicht.Enabled = False
'
'        mnuBearbeitenInd(MENU_F2).Enabled = True
'        mnuBearbeitenInd(MENU_F3).Enabled = True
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
'        flxarbeit(0).SelectionMode = flexSelectionFree
'        flxarbeit(0).col = flxarbeit(0).Cols - 1
'        flxarbeit(0).ColSel = flxarbeit(0).col
'
'        flxarbeit(0).BackColorSel = vbMagenta
'
'        With flxInfo(0)
'            .BackColorSel = vbMagenta
'            .row = 0
'            .col = 1
'            .Enabled = True
'            .SetFocus
'        End With
'
'        h$ = Me.Caption
'        Me.Caption = h$ + " (EDITIER-MODUS)"
'
'End Select
'
'For i% = 0 To 7
'    cmdToolbar(i% + 1).Enabled = mnuBearbeitenInd(i%).Enabled
'Next i%
'For i% = 8 To 15
'    cmdToolbar(i% + 1).Enabled = mnuBearbeitenInd(i% + 1).Enabled
'Next i%
'
'KeinRowColChange% = False
'
'opToolbar.ShowToolbar
'
'ProgrammModus% = NeuerModus%

Call DefErrPop
End Sub

Private Sub cmdDatei_Click(index As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("cmdDatei_Click")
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
Dim erg%

If (index = 0) Then
    StammdatenModus% = index
    Caption = "SonderPreise"
End If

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
Dim i%, j%, h$

If (ProgrammModus% = 1) Then
Else
    Unload Me
End If

Call DefErrPop
End Sub

Private Sub cmdOk_Click(index As Integer)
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
Dim i%, KuNr%, ind%, erg%, row%, col%
Dim lInd&
Dim h$, h2$, pzn$, txt$, sErg$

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
End If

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
    Me.WindowState = vbMinimized
ElseIf (index <= 8) Then
    Call mnuBearbeitenInd_Click(index - 1)
ElseIf (index <= 16) Then
    Call mnuBearbeitenInd_Click(index)
ElseIf (index = 19) Then
'    Call mnuBeenden_Click
End If

Call DefErrPop
End Sub

Private Sub flxarbeit_DblClick(index As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("flxarbeit_DblClick")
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

cmdOk(0).Value = True

Call DefErrPop
End Sub

'Private Sub flxarbeit_GotFocus(Index As Integer)
''DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
'Call DefErrFnc("flxarbeit_GotFocus")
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
'Call AuswahlKurzInfo
'
'With flxarbeit(Index)
'    .HighLight = flexHighlightAlways
'    .col = .FixedCols
''    .ColSel = .Cols - 1
'End With
'
'Call DefErrPop
'End Sub

'Private Sub flxarbeit_KeyPress(index As Integer, KeyAscii As Integer)
Private Sub flxarbeit_KeyDown(index As Integer, KeyCode As Integer, Shift As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("flxarbeit_KeyDown")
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
Dim EditRow%, EditCol%, rInd%
Dim lId&
'Dim iBookmark As Variant

If (KeyCode = vbKeyDelete) Then
    With flxarbeit(0)
        EditRow% = .row
        EditCol% = .col
            
        .TextMatrix(EditRow%, EditCol%) = ""
        
        lId = xVal(.TextMatrix(EditRow%, .Cols - 2))
        SQLStr = "UPDATE SonderPreise SET"
        If (EditCol% = 5) Then
            SQLStr = SQLStr + " GültigAb='" + "01.01.1900" + "'"
        ElseIf (EditCol% = 6) Then
            SQLStr = SQLStr + " GültigBis='" + "01.01.1900" + "'"
        ElseIf (EditCol% = 7) Then
            SQLStr = SQLStr + " AuswahlKz='" + " " + "'"
        ElseIf (EditCol% = 8) Then
            SQLStr = SQLStr + " SonderPreis=" + CStr(0)
        End If
        SQLStr = SQLStr + " WHERE Id=" + CStr(lId)
        Call Artikel.ActiveConn.Execute(SQLStr, lRecs&, adExecuteNoRecords)
        
'        rInd% = xVal(.TextMatrix(EditRow%, .Cols - 2))
'        SonderPrRec.Bookmark = SonderPrBookmarks(rInd%)
'        SonderPrRec.Edit
'        If (EditCol% = 5) Then
'            SonderPrRec!GültigAb = CDate("01.01.00")
'        ElseIf (EditCol% = 6) Then
'            SonderPrRec!GültigBis = CDate("01.01.00")
'        ElseIf (EditCol% = 7) Then
'            SonderPrRec!AuswahlKz = " "
'        ElseIf (EditCol% = 8) Then
'            SonderPrRec!SonderPreis = 0
'        End If
'        SonderPrRec.Update
    End With
End If

Call DefErrPop
End Sub

'Private Sub flxarbeit_LostFocus(Index As Integer)
''DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
'Call DefErrFnc("flxarbeit_LostFocus")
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
'With flxarbeit(Index)
'    .HighLight = flexHighlightNever
'End With
'
'Call DefErrPop
'End Sub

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
    
If (picToolTip.Visible = True) Then
    picToolTip.Visible = False
End If

'If ((flxarbeit(0).Visible = True) And (KeinRowColChange% = False)) Then
If (KeinRowColChange% = False) And (HochfahrenAktiv% = False) And (flxarbeit(0).Redraw) Then
'    Call AuswahlKurzInfo
    Call HighlightZeile
    flxInfo(0).row = 0
    flxInfo(0).col = 0
End If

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

cmdOk(0).Value = True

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
'Dim i%, ArbeitRow%, InfoRow%, arow%, aCol%, erg%
'Dim stSatz&, st2Satz&
'Dim pzn$
'
'If (index = 0) Then
'    ArbeitRow% = flxarbeit(0).row
'
'    With flxInfo(0)
'        arow% = .row
'        aCol% = .col
'
'        InfoRow% = 0
'
'        For i% = InfoRow% To (.Rows - 1)
'            .TextMatrix(i%, 0) = ""
'        Next i%
'        For i% = 0 To (.Rows - 1)
'            .row = i%
'            .col = 0
'            .CellFontBold = True
'            .CellForeColor = .ForeColor
'        Next i%
'        .row = arow%
'        .col = aCol%
'    End With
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
Dim ind%
Dim h$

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
        picToolTip.Left = cmdToolbar(ind%).Left
        picToolTip.Top = 660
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
Dim i%, j%, erg%, MaxWi%, MaxWi2%, wi%, spBreite%, val2%, X%, x2%
Dim xpos%, iLief%(1), iRows%, ind%
Dim l&, val1&
Dim dVal#
Dim h$, h2$(1)
Dim c As Control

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
'Width = Screen.Width - (500 * wpara.BildFaktor)
'Height = Screen.Height - (1000 * wpara.BildFaktor)
'Top = (Screen.Height - Height) / 2
'Left = (Screen.Width - Width) / 2

'Me.Height = wpara.WorkAreaHeight
'Me.WindowState = vbMaximized

INI_DATEI = CurDir + "\winop.ini"
   
With picSave
    .Left = 0
    .Top = 0
    .Width = ScaleWidth
    .Height = ScaleHeight
    .ZOrder 0
    .Visible = True
End With

'Call wpara.InitEndSub(Me)
Set opToolbar = New clsToolbar
'Call opToolbar.InitToolbar(Me, INI_DATEI, INI_SECTION)
If (para.Newline) Then
    Call opToolbar.InitToolbar(Me, App.EXEName, INI_SECTION)
Else
    Call opToolbar.InitToolbar(Me, INI_DATEI, INI_SECTION)
End If

Caption = "SonderPreise"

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

'''''''''''''''
AnzLblAnzahl% = 1

lblAnzahl(0).Caption = "Artikelstamm"
lblAnzahlWert(0).Caption = String(10, "9")

Call wpara.InitFont(Me)
Call HoleIniWerte

Call InitDateiButtons

Call InitAnimation

'''''''''''''''''''''''

'Set ArbeitMain = New clsArbeitBereich
'Call ArbeitMain.InitArbeitBereich(flxarbeit(0), INI_DATEI, ARBEIT_SECTION)

Set InfoMain = New clsInfoBereich
Call InfoMain.InitInfoBereich(flxInfo(0), INI_DATEI, INFO_SECTION, 0)
Call InfoMain.ZeigeInfoBereich("", False)
Call ZeigeInfoBereichAdd(0)
flxInfo(0).row = 0
flxInfo(0).col = 0

Set opBereich = New clsOpBereiche
Call opBereich.InitBereich(Me, opToolbar)
opBereich.ArbeitTitel = False
opBereich.ArbeitLeerzeileOben = True
opBereich.ArbeitWasDarunter = False
opBereich.InfoTitel = False
opBereich.InfoZusatz = ArtikelStatistik%
opBereich.InfoAnzZeilen = InfoMain.AnzInfoZeilen
opBereich.AnzahlButtons = -2

mnuZusatzInfo.Checked = ArtikelStatistik%

ProgrammModus% = 0

flxarbeit(0).Visible = True
flxInfo(0).Visible = True

With flxarbeit(0)
    .Rows = 2
    .FixedRows = 1
            
    .Cols = 11
    .FormatString = "<PZN|<Name|>Menge|<Eh|>VK|>GültigAb|>GültigBis|<AuswahlKz|>SonderVK||"
    .FixedCols = 5
End With

'mnuBearbeitenLayout.Enabled = False

'mnuZusatzInfo.Enabled = False

Font.Name = wpara.FontName(1)
Font.Size = wpara.FontSize(1)

Call WechselModus(1)
Call WechselModus(0)

HochfahrenAktiv% = False
picBack(0).Visible = True

lblAnzahl(0).Caption = "Anzahl Preise"

tmrStart.Enabled = True

'tabStammdaten.Tab = 0

Call WheelHook(Me.hWnd)

Call DefErrPop
End Sub

Private Sub Form_Unload(Cancel As Integer)
Call WheelUnHook(Me.hWnd)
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
Dim i%, j%, spBreite%
Dim sp&

With flxarbeit(0)
    Font.Bold = True
    .ColWidth(0) = TextWidth(String(8, "9"))
    .ColWidth(1) = 0
    .ColWidth(2) = TextWidth("XXXXXX")
    .ColWidth(3) = TextWidth("XXX")
    .ColWidth(4) = TextWidth("999999.99")
    .ColWidth(5) = TextWidth("999.99.99")
    .ColWidth(6) = TextWidth("999.99.99")
    .ColWidth(7) = TextWidth(String(10, "X"))
    .ColWidth(8) = TextWidth("999999.99")
    .ColWidth(9) = 0
    .ColWidth(10) = wpara.FrmScrollHeight
    Font.Bold = False

    spBreite% = 0
    For i% = 0 To (.Cols - 1)
        If (.ColWidth(i%) > 0) Then
            .ColWidth(i%) = .ColWidth(i%) + TextWidth("X")
        End If
        spBreite% = spBreite% + .ColWidth(i%)
    Next i%
    If (spBreite% > .Width) Then
        spBreite% = .Width
    End If
    .ColWidth(1) = .Width - spBreite%
End With

With flxInfo(0)
    sp& = .Width / 6    '8
    .ColWidth(0) = 0    '2 * sp&
    For i% = 1 To 6
        .ColWidth(i%) = sp&
    Next i%
End With
'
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

With lblAnzahlWert(0)
    .Left = Me.ScaleWidth - wpara.LinksX - .Width
    .Top = wpara.TitelY
End With
With lblAnzahl(0)
    .Left = lblAnzahlWert(0).Left - .Width - 150
    .Top = wpara.TitelY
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

For i% = 0 To (AnzLblAnzahl% - 1)
    lblAnzahl(i%).BackColor = wpara.FarbeArbeit
    lblAnzahlWert(i%).BackColor = wpara.FarbeArbeit
Next i%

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
Dim pzn$, ch$, ActKontrollen$, ActZusatz$, actzuordnung$

iRow% = flxInfo(0).row
iCol% = flxInfo(0).col

With flxarbeit(0)
    pzn$ = .TextMatrix(.row, 0)
End With

If (pzn$ <> "") Then
    Call InfoMain.ZeigeInfoBereich(pzn$, True)
    'If (ActiveControl.Name <> flxInfo(0).Name) Then
    '    Call ZeigeInfoBereichAdd(0)
    'End If
End If

flxInfo(0).row = iRow%
flxInfo(0).col = iCol%

If (opBereich.InfoZusatz) Then
    Call opBereich.ZeigeInfoZusatz(pzn$)
End If

'SQLStr$ = "SELECT * FROM Artikel WHERE PZN = " + PznString(Val(pzn))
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
opToolbar.ShowToolbar

Call DefErrPop
End Sub

Sub ZeigeInfoBereichAdd(index%)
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

'If (CheckÄnderung%) Then
'    Call Programmende
'Else
'    Cancel = True
'End If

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
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Dim i%, erg%, row%, col%, ind%, iAusr%, bm%, IstNeu%, KpKalk%
Dim bmo!
Dim l&
Dim pzn$, txt$, mErg$, h$

If (para.Newline) Then
    ind = index
    If (ind <= MENU_F9) Then
        ind = ind + 1
    End If
    Call opToolbar.Click(-ind)
End If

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
            Call InsertSonderPreis
        End If
    
    Case MENU_F3

    Case MENU_F5
        If (ProgrammModus% = 1) Then
            If (ActiveControl.Name = flxInfo(0).Name) Then
                Call InfoMain.LoescheInfoBelegung(flxInfo(0).row, (flxInfo(0).col - 1) \ 2)
                opBereich.InfoAnzZeilen = InfoMain.AnzInfoZeilen
                Call opBereich.RefreshBereich
                Call ZeigeInfo
            End If
        Else
            Call LöscheSonderPreis
        End If
        
    Case MENU_F6
        Call DruckeSonderPreise
    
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
            With flxarbeit(0)
                pzn$ = .TextMatrix(.row, 0)
                txt$ = Trim(.TextMatrix(.row, 1)) + "   " + Trim(.TextMatrix(.row, 2)) + " " + Trim(.TextMatrix(.row, 3))
            End With
            Call ZusatzFenster(ZUSATZ_ARTIKEL, pzn$, txt$)
        End If
    
    Case MENU_SF2
            With flxarbeit(0)
                pzn$ = .TextMatrix(.row, 0)
                txt$ = Trim(.TextMatrix(.row, 1)) + "   " + Trim(.TextMatrix(.row, 2)) + " " + Trim(.TextMatrix(.row, 3))
            End With
            Call AnzeigeFenster(TEXT_BESTELLSTATUS, pzn$, txt$)
    
    Case MENU_SF3
    
    Case MENU_SF4
        If (LagerBewDB.DBvorhanden) Then
            LagerBewDB.OpenDB
            frmLagerBew.Show 1
            LagerBewDB.CloseDB
        Else
            LagerBew.OpenDatei
            frmLagerBew.Show 1
            LagerBew.CloseDatei
        End If
    
    Case MENU_SF5
        With flxarbeit(0)
            pzn$ = .TextMatrix(.row, 0)
        End With
        Call ZeigeStatistik(pzn$)
        
    Case MENU_SF6
    
    Case MENU_SF7
        Call NeuesDatumBis
        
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

Private Sub mnuDateiInd_Click(index As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("mnuDateiInd_Click")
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

cmdDatei(index).Value = True

Call DefErrPop
End Sub

Private Sub mnuBearbeitenZusatzInd_Click(index As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("mnuBearbeitenZusatzInd_Click")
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

Sub mnuBeenden_Click()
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

'If (CheckÄnderung%) Then
'    Call Programmende
'End If
Unload Me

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
On Error Resume Next

If (HochfahrenAktiv%) Then Call DefErrPop: Exit Sub

If (Me.WindowState = vbMinimized) Then Call DefErrPop: Exit Sub

Call opBereich.ResizeWindow

picSave.Visible = False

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

Sub EditArbeitName()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("EditArbeitName")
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

Private Sub tmrStart_Timer()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("tmrStart_Timer")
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

tmrStart.Enabled = False

'Call OpenCreateDBs

If (Artikel.SqlServerDB) Then
    SQLStr$ = "DELETE SONDERPREISE WHERE (LöschKz>0) OR (SONDERPREIS=0)"
Else
    SQLStr$ = "DELETE * FROM SONDERPREISE WHERE (LöschKz>0) OR (SONDERPREIS=0)"
End If
Call Artikel.ActiveConn.Execute(SQLStr, lRecs&, adExecuteNoRecords)

Call EinlesenSonderPreise

Call DefErrPop
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("Form_KeyPress")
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


Sub EndeDll()
End
End Sub

Sub InitDateiButtons()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("InitDateiButtons")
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

For i% = 1 To 1
    Load cmdDatei(i%)
Next i%

For i% = 0 To 1
    cmdDatei(i%).Top = 0
    cmdDatei(i%).Left = i% * 900
    cmdDatei(i%).Visible = True
    cmdDatei(i%).ZOrder 1
Next i%

cmdDatei(0).Caption = "&A"
cmdDatei(1).Caption = "&H"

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
Dim i%, ind%, lInd%, rInd%, EditRow%, EditCol%, aRow%, m%, aMeng%, iLief%, IstBesorger%, iDat%
Dim EditModi%(5), FmeInd%, iUbound%
Dim lId&
Dim aZr!, zr!
Dim h$, h2$
Dim iFlex As MSFlexGrid
            
With flxarbeit(0)
    EditRow% = .row
    EditCol% = .col
End With

EditModus% = EDIT_DATUM
If (EditCol% = 7) Then
    EditModus% = EDIT_ALLES
ElseIf (EditCol% = 8) Then
    EditModus% = EDIT_KOMMA
End If

Load frmEdit
With frmEdit
    .Left = picBack(0).Left
    .Left = .Left + flxarbeit(0).Left + flxarbeit(0).ColPos(EditCol%) + 45
    .Left = .Left + Left + wpara.FrmBorderHeight
    
    .Top = picBack(0).Top
    .Top = .Top + flxarbeit(0).Top + flxarbeit(0).RowHeight(0) * (EditRow% - flxarbeit(0).TopRow + 1)
    .Top = .Top + Top + wpara.FrmBorderHeight + wpara.FrmCaptionHeight + wpara.FrmMenuHeight
    
    .Width = flxarbeit(0).ColWidth(EditCol%)
    .Height = frmEdit.txtEdit.Height
End With

h$ = flxarbeit(0).TextMatrix(EditRow%, EditCol%)

With frmEdit.txtEdit
    .Width = frmEdit.ScaleWidth
    .Left = 0
    .Top = 0
    .text = h$
    .BackColor = vbWhite
    .Visible = True
End With


With flxarbeit(0)
    aRow% = .row
    .row = 0
    .CellFontBold = True
    .row = aRow%
End With

frmEdit.Show 1
            
With flxarbeit(0)
    aRow% = .row
    .row = 0
    .CellFontBold = False
    .row = aRow%
End With

If (EditErg%) Then
    With flxarbeit(0)
        h$ = .TextMatrix(EditRow%, EditCol%)
        If (h$ <> EditTxt$) Then
            .TextMatrix(EditRow%, EditCol%) = EditTxt$
            
            lId = xVal(.TextMatrix(EditRow%, .Cols - 2))
            SQLStr = "UPDATE SonderPreise SET"
            If (EditCol% = 5) Then
                iDat% = iDate(EditTxt$)
                If (iDat% > 0) Then
                    SQLStr = SQLStr + " GültigAb='" + Format(dDatum(iDat%), "DD.MM.YYYY") + "'"
                Else
                    SQLStr = SQLStr + " GültigAb='" + "01.01.00" + "'"
                End If
            ElseIf (EditCol% = 6) Then
                iDat% = iDate(EditTxt$)
                If (iDat% > 0) Then
                    SQLStr = SQLStr + " GültigBis='" + Format(dDatum(iDat%), "DD.MM.YYYY") + "'"
                Else
                    SQLStr = SQLStr + " GültigBis='" + "01.01.00" + "'"
                End If
            ElseIf (EditCol% = 7) Then
                SQLStr = SQLStr + " AuswahlKz='" + EditTxt + "'"
            ElseIf (EditCol% = 8) Then
                SQLStr = SQLStr + " SonderPreis=" + uFormat(xVal(EditTxt$), "0.00")
            End If
            SQLStr = SQLStr + " WHERE Id=" + CStr(lId)
            Call Artikel.ActiveConn.Execute(SQLStr, lRecs&, adExecuteNoRecords)
            
'            rInd% = xVal(.TextMatrix(EditRow%, .Cols - 2))
'            SonderPrRec.Bookmark = SonderPrBookmarks(rInd%)
''            SonderPrRec.Edit
'            If (EditCol% = 5) Then
'                iDat% = iDate(EditTxt$)
'                If (iDat% > 0) Then
'                    SonderPrRec!GültigAb = dDatum(iDat%)
'                Else
'                    SonderPrRec!GültigAb = 0
'                End If
'            ElseIf (EditCol% = 6) Then
'                iDat% = iDate(EditTxt$)
'                If (iDat% > 0) Then
'                    SonderPrRec!GültigBis = dDatum(iDat%)
'                Else
'                    SonderPrRec!GültigBis = 0
'                End If
'            ElseIf (EditCol% = 7) Then
''                If (EditTxt$ = "") Then
''                    EditTxt$ = " "
''                End If
'                SonderPrRec!AuswahlKz = EditTxt$
'            ElseIf (EditCol% = 8) Then
'                SonderPrRec!SonderPreis = xVal(EditTxt$) * 100!
'            End If
'            SonderPrRec.Update
        End If
    End With
End If

With flxarbeit(0)
    If (EditCol% < (.Cols - 3)) Then
        .col = .col + 1
    End If
End With

Call DefErrPop
End Sub
      
Sub AnzeigeKommentar(h$, AktIndex%)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("AnzeigeKommentar")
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

Function DruckeSonderPreise%()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("DruckeSonderPreise%")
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
Dim i%, j%, ErstZeile%, drucken%, ze%, aRow%
Dim dPreis#
Dim h$

Call StartAnimation(Me, "Ausdruck wird erstellt ...")

BezugTitel$ = "SonderPreise"

AnzDruckSpalten% = 9
ReDim DruckSpalte(AnzDruckSpalten% - 1)
With DruckSpalte(0)
    .Titel = "Pzn"
    .TypStr = String$(9, "9")   '8
    .Ausrichtung = "L"
End With
With DruckSpalte(1)
    .Titel = "Artikel"
    .TypStr = String$(35, "X")  '28
    .Ausrichtung = "L"
End With
With DruckSpalte(2)
    .Titel = ""
    .TypStr = String$(6, "X")
    .Ausrichtung = "R"
End With
With DruckSpalte(3)
    .Titel = ""
    .TypStr = String$(4, "X")
    .Ausrichtung = "L"
End With
With DruckSpalte(4)
    .Titel = "VK"
    .TypStr = String$(8, "9")
    .Ausrichtung = "R"
End With
With DruckSpalte(5)
    .Titel = "GültigAb"
    .TypStr = String$(9, "9")
    .Ausrichtung = "R"
End With
With DruckSpalte(6)
    .Titel = "GültigBis"
    .TypStr = String$(9, "9")
    .Ausrichtung = "R"
End With
With DruckSpalte(7)
    .Titel = "AuswahlKz"
    .TypStr = String$(10, "X")
    .Ausrichtung = "L"
End With
With DruckSpalte(8)
    .Titel = "SonderVK"
    .TypStr = String$(8, "9")
    .Ausrichtung = "R"
End With

Call InitDruckZeile(True)

DruckSeite% = 0
            
ErstZeile% = True
ze% = 0
With flxarbeit(0)
    .Redraw = False
    
    aRow% = .row
    For i% = .FixedRows To (.Rows - 1)
        .row = i%
        .col = 0
        
        drucken% = (.CellFontItalic = False)
        If (drucken%) Then
            dPreis# = xVal(.TextMatrix(i%, 8))
            drucken% = (dPreis# > 0.01)
        End If
        
        If (drucken%) Then
            If (ErstZeile%) Then
                Call DruckKopf(BezugTitel$)
                ErstZeile% = 0
            End If
                
            h$ = ""
            For j% = 0 To 8
                h$ = h$ + .TextMatrix(i%, j%) + vbTab
            Next j%
            Call DruckZeile(h$)
            
            ze% = ze% + 1
            If (ze% Mod 3 = 0) Then
                Printer.CurrentY = Printer.CurrentY + 60
            End If
            
            If (Printer.CurrentY > Printer.ScaleHeight - 1100) Then
                Call DruckFuss
                Call DruckKopf(BezugTitel$)
            End If
        End If
    Next i%
    
    .row = aRow%
    .col = .FixedCols
    .ColSel = .col
    
    .Redraw = True
End With

If (ErstZeile% = 0) Then
    Call DruckFuss(False)
    Printer.EndDoc
End If

DruckeSonderPreise% = Not (ErstZeile%)

Call StopAnimation(Me)

Call DefErrPop
End Function

Sub frmActionUnload()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("frmActionUnload")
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

'Function OpenCreateDBs%()
''DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
'Call DefErrFnc("OpenCreateDBs%")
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
'Dim Td As TableDef
'Dim Idx As index
'Dim Fld As Field
'Dim IxFld As Field
'Dim i%, ret%, dummy%, DbNeu%, DOS_SONDERPR%, iDat%
'Dim dPreis#
'Dim h$
'
'ret% = True
'
'DbNeu% = 0
'
'On Error Resume Next
'Err.Clear
'Set SonderPrDB = OpenDatabase(SONDERPR_DB, False, False)
'If Err.Number <> 0 Then
'    DbNeu% = True
'
'    On Error GoTo DefErr
'    If Dir(SONDERPR_DB) <> "" Then Kill SONDERPR_DB
'    Set SonderPrDB = CreateDatabase(SONDERPR_DB, dbLangGeneral)
'
'    'Tabelle SonderPreise
'    Set Td = SonderPrDB.CreateTableDef("SonderPreise")
'
'    Set Fld = Td.CreateField("Pzn", dbText)
'    Fld.AllowZeroLength = False
'    Fld.Size = 7
'    Td.Fields.Append Fld
'
''    Set Fld = Td.CreateField("Kurz", dbText)
''    Fld.AllowZeroLength = False
''    Fld.Size = 28
''    Td.Fields.Append Fld
''
''    Set Fld = Td.CreateField("Menge", dbText)
''    Fld.AllowZeroLength = False
''    Fld.Size = 5
''    Td.Fields.Append Fld
''
''    Set Fld = Td.CreateField("Einheit", dbText)
''    Fld.AllowZeroLength = False
''    Fld.Size = 2
''    Td.Fields.Append Fld
'
'    Set Fld = Td.CreateField("GültigAb", dbDate)
'    Td.Fields.Append Fld
'
'    Set Fld = Td.CreateField("GültigBis", dbDate)
'    Td.Fields.Append Fld
'
'    Set Fld = Td.CreateField("AuswahlKz", dbText)
'    Fld.AllowZeroLength = False
'    Fld.Size = 20
'    Td.Fields.Append Fld
'
'    Set Fld = Td.CreateField("SonderPreis", dbLong)
'    Td.Fields.Append Fld
'
'    Set Fld = Td.CreateField("Gelöscht", dbBoolean)
'    Td.Fields.Append Fld
'
'
'    ' Indizes für SonderPreise
'    Set Idx = Td.CreateIndex()
'    Idx.Name = "PZN"
'    Idx.Primary = True
'    Idx.Unique = False
'    Set IxFld = Idx.CreateField("Pzn")
'    Idx.Fields.Append IxFld
'    Td.Indexes.Append Idx
'
'    Set Idx = Td.CreateIndex()
'    Idx.Name = "Gelöscht"
'    Idx.Primary = False
'    Idx.Unique = False
'    Set IxFld = Idx.CreateField("Gelöscht")
'    Idx.Fields.Append IxFld
'    Td.Indexes.Append Idx
'
'    SonderPrDB.TableDefs.Append Td
'
'    SonderPrDB.Close
'    Set SonderPrDB = OpenDatabase(SONDERPR_DB, False, False)
'End If
'Set SonderPrRec = SonderPrDB.OpenRecordset("SonderPreise", dbOpenTable)
'
'On Error GoTo DefErr
'
'If (DbNeu%) Then
'    h$ = "sonderpr.dat"
'    If (Dir(h$) <> "") Then
'        DOS_SONDERPR% = FileOpen(h$, "R")
'        Do
'            If (EOF(DOS_SONDERPR%)) Then
'                Exit Do
'            End If
'
'            Get #DOS_SONDERPR%, , DosSonderPr
'
'            With DosSonderPr
'                If (xVal(.pzn) > 0) Then
'                    dPreis# = .Preis
'        '            Call DxToIEEEd(dPreis#)
'                    If (dPreis# > 0) Then
'                        SonderPrRec.AddNew
'
'                        SonderPrRec!pzn = .pzn
'                        SonderPrRec!AuswahlKz = .Auswahl
'
'                        SonderPrRec!SonderPreis = dPreis# * 100&
'
'                        iDat% = CVDat(.abDat)
'                        If (iDat% > 0) Then
'                            SonderPrRec!GültigAb = dDatum(iDat%)
'                        End If
'
'                        iDat% = CVDat(.bisDat)
'                        If (iDat% > 0) Then
'                            SonderPrRec!GültigBis = dDatum(iDat%)
'                        End If
'
'                        SonderPrRec.Update
'                    End If
'                End If
'            End With
'
'        Loop
'        Close #DOS_SONDERPR%
'    End If
'Else
'    SQLStr$ = "DELETE * FROM SONDERPREISE WHERE GELÖSCHT OR SONDERPREIS=0"
'    SonderPrDB.Execute (SQLStr$)
'End If
'
'OpenCreateDBs% = ret%
'
'Call DefErrPop
'End Function

Sub EinlesenSonderPreise(Optional SuchPzn$ = "")
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("EinlesenSonderPreise")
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
Dim lAnz&, l&
Dim h$, pzn$
Dim bGelöscht As Boolean
Dim sRec As New ADODB.Recordset

lAnz& = 0

Me.MousePointer = vbHourglass

'Set SonderPrRec = SonderPrDB.OpenRecordset("SonderPreise", dbOpenTable)
'SonderPrRec.index = "Pzn"

lAnz& = 0
SQLStr = "SELECT COUNT(*) AS Anz FROM SonderPreise"
sRec.Open SQLStr, Artikel.ActiveConn
If Not (sRec.EOF) Then
    lAnz& = sRec!anz
End If
sRec.Close

SQLStr$ = "SELECT * FROM SonderPreise"
SQLStr = SQLStr + " ORDER BY Id"
FabsErrf = Artikel.OpenRecordset(SonderPrRec, SQLStr, 0)

With flxarbeit(0)
    .Redraw = False
    .Rows = .FixedRows
    If (lAnz > 0) Then
'        ReDim SonderPrBookmarks(lAnz&)
        
        SonderPrRec.MoveFirst
        l& = 1
        Do
            If (SonderPrRec.EOF) Then
                Exit Do
            End If
            
            pzn$ = PznString(SonderPrRec!pzn)
            
            h$ = pzn$
            
            SQLStr$ = "SELECT * FROM Artikel WHERE PZN = " + pzn
            FabsErrf = Artikel.OpenRecordset(ArtikelRec, SQLStr)
            ArtikelRec.Close
            
            If (FabsErrf% = 0) Then
            Else
                SQLStr$ = "SELECT * FROM TAXE WHERE PZN = " + SqlPzn(pzn$)
                'Set TaxeRec = TaxeDB.OpenRecordset(SQLStr$)
                On Error Resume Next
                TaxeRec.Close
                Err.Clear
                On Error GoTo DefErr
                TaxeRec.Open SQLStr, taxeAdoDB.ActiveConn
                If (TaxeRec.EOF = False) Then
                    FabsErrf = 0
                    Call Taxe2ast(pzn$)
                End If
            End If
    
            If (FabsErrf% = 0) Then
                h$ = h$ + vbTab + ast.KurzNeu
                h$ = h$ + vbTab + ast.MengNeu
                h$ = h$ + vbTab + ast.meh
                h$ = h$ + vbTab + Format(ast.avp, "0.00")
            Else
                h$ = h$ + vbTab
                h$ = h$ + vbTab
                h$ = h$ + vbTab
                h$ = h$ + vbTab
            End If
            
            h$ = h$ + vbTab
            If (Not (IsNull(SonderPrRec!GültigAb))) Then
                If (Year(SonderPrRec!GültigAb) > 2000) Then
                    h$ = h$ + Format(SonderPrRec!GültigAb, "DDMMYY")
                End If
            End If
            
            h$ = h$ + vbTab
            If (Not (IsNull(SonderPrRec!GültigBis))) Then
                If (Year(SonderPrRec!GültigBis) > 2000) Then
                    h$ = h$ + Format(SonderPrRec!GültigBis, "DDMMYY")
                End If
            End If
            
            h$ = h$ + vbTab + Trim(SonderPrRec!AuswahlKz)
            h$ = h$ + vbTab + Format(SonderPrRec!SonderPreis, "0.00")
            h$ = h$ + vbTab + Format(SonderPrRec!Id, "0")   'Format(l&, "0")
            .AddItem h$
            
'            SonderPrBookmarks(l&) = SonderPrRec.Bookmark
            l& = l& + 1
            
            bGelöscht = CheckNullByte(SonderPrRec!LöschKz)
            
            .FillStyle = flexFillRepeat
            .col = 0
            .RowSel = .row
            .ColSel = .Cols - 1
            .CellFontItalic = bGelöscht
            
            .row = .Rows - 1
            .col = .FixedCols
            .RowSel = .row
            .ColSel = .Cols - 1
            If (bGelöscht) Then
                .CellBackColor = vbGrayText
            Else
                .CellBackColor = vbWhite
            End If
            .FillStyle = flexFillSingle
            
            SonderPrRec.MoveNext
        Loop
    End If
    
    If (.Rows = 1) Then
        .AddItem vbTab + "(leere Liste)"
    End If
    
    .row = .FixedRows
    .col = 1
    .RowSel = .Rows - 1
    .ColSel = 3
    .Sort = 5
    
    .TopRow = .FixedRows
    .row = .FixedRows
    .col = 5
    
    If (SuchPzn$ <> "") Then
        For i% = .FixedRows To (.Rows - 1)
            If (.TextMatrix(i%, 0) = SuchPzn$) Then
                If (.TextMatrix(i%, 5) = "") And (.TextMatrix(i%, 6) = "") And (.TextMatrix(i%, 7) = "") And (xVal(.TextMatrix(i%, 8)) = 0) Then
                    .row = i%
                    Exit For
                End If
            End If
        Next i%
    End If
    
    If (.row < .TopRow) Then
        .TopRow = .row
    Else
        If (.row >= (.TopRow + opBereich.ArbeitAnzZeilen - 2)) Then
            .TopRow = .row - opBereich.ArbeitAnzZeilen + 2
        End If
    End If
    
    .Redraw = True
End With
Call HighlightZeile

lblAnzahlWert(0).Caption = Format(lAnz&, "0")

Me.MousePointer = vbNormal

Call DefErrPop
End Sub

Sub InsertSonderPreis()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("InsertSonderPreis")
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
Dim ind%, bm%, nm%, vorz%
Dim lAnz&
Dim h$, pzn$, txt$, mErg$

mErg$ = Matchcode(0, pzn$, txt$, False, True, True)
If (mErg$ <> "") Then
'    SonderPrRec.AddNew
'    SonderPrRec!pzn = pzn$
'    SonderPrRec!AuswahlKz = " "
'    SonderPrRec!GültigAb = CDate("01.01.00")
'    SonderPrRec!GültigBis = CDate("01.01.00")
'    SonderPrRec!SonderPreis = 0
'    SonderPrRec.Update
    
    If (InStr(mErg$, "@") > 0) Then
        Do
            If (mErg$ = "") Then Exit Do
            
            ind% = InStr(mErg$, vbTab)
            h$ = Left$(mErg$, ind% - 1)
            mErg$ = Mid$(mErg$, ind% + 1)
            
            vorz% = 1
            If (Right$(h$, 1) = "-") Then
                vorz% = -1
                h$ = Left$(h$, Len(h$) - 1)
            End If
            ind% = InStr(h$, "@")
            pzn$ = Left$(h$, ind% - 1)
            h$ = Mid$(h$, ind% + 1)
            
            ind% = InStr(h$, "@")
            txt$ = Left$(h$, ind% - 1)
            h$ = Mid$(h$, ind% + 1)
            
            ind% = InStr(h$, "@")
            bm% = Val(Left$(h$, ind% - 1))
            h$ = Mid$(h$, ind% + 1)
            
            ind% = InStr(h$, "@")
            nm% = Val(Left$(h$, ind% - 1))
            h$ = Mid$(h$, ind% + 1)
        
            SQLStr = "INSERT INTO SonderPreise (Pzn,GültigAb,GültigBis,AuswahlKz,SonderPreis,LöschKz)"
            SQLStr = SQLStr + " VALUES (" + pzn$ + ",'01.01.1900','01.01.1900',' ',0,0)"
            Call Artikel.ActiveConn.Execute(SQLStr, lRecs&, adExecuteNoRecords)
    
'            SonderPrRec.AddNew
'            SonderPrRec!pzn = pzn$
'            SonderPrRec!AuswahlKz = " "
'            SonderPrRec!GültigAb = CDate("01.01.00")
'            SonderPrRec!GültigBis = CDate("01.01.00")
'            SonderPrRec!SonderPreis = 0
'            SonderPrRec.Update
        Loop
    Else
        SQLStr = "INSERT INTO SonderPreise (Pzn,GültigAb,GültigBis,AuswahlKz,SonderPreis,LöschKz)"
        SQLStr = SQLStr + " VALUES (" + pzn$ + ",'01.01.1900','01.01.1900',' ',0,0)"
        Call Artikel.ActiveConn.Execute(SQLStr, lRecs&, adExecuteNoRecords)
    
'        SonderPrRec.AddNew
'        SonderPrRec!pzn = pzn$
'        SonderPrRec!AuswahlKz = " "
'        SonderPrRec!GültigAb = CDate("01.01.00")
'        SonderPrRec!GültigBis = CDate("01.01.00")
'        SonderPrRec!SonderPreis = 0
'        SonderPrRec.Update
    End If
    
    Call EinlesenSonderPreise(pzn$)
End If

Call DefErrPop
End Sub

Sub LöscheSonderPreis()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("LöscheSonderPreis")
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
Dim bGelöscht As Boolean
Dim EditRow%, EditCol%, rInd%, bGeloescht%
Dim lId&
Dim h$, pzn$, txt$, sErg$

With flxarbeit(0)
    EditRow% = .row
    EditCol% = .col
        
    bGeloescht = 0
    lId = xVal(.TextMatrix(EditRow%, .Cols - 2))
    SQLStr = "SELECT * FROM SonderPreise"
    SQLStr = SQLStr + " WHERE Id=" + CStr(lId)
    FabsErrf = Artikel.OpenRecordset(SonderPrRec, SQLStr, 0)
    If (FabsErrf = 0) Then
        SQLStr = "UPDATE SonderPreise SET"
        If (SonderPrRec!LöschKz) Then
            bGeloescht = 0
        Else
            bGeloescht = 1
        End If
        SQLStr = SQLStr + " LöschKz=" + CStr(bGeloescht)
        SQLStr = SQLStr + " WHERE Id=" + CStr(lId)
        Call Artikel.ActiveConn.Execute(SQLStr, lRecs&, adExecuteNoRecords)
    End If
        
    
'    rInd% = xVal(.TextMatrix(EditRow%, .Cols - 2))
'    SonderPrRec.Bookmark = SonderPrBookmarks(rInd%)
'
'    SonderPrRec.Edit
'    bGelöscht = Not (SonderPrRec!Gelöscht)
'    SonderPrRec!Gelöscht = bGelöscht
'    SonderPrRec.Update
    
    .Redraw = False
    .FillStyle = flexFillRepeat
    .col = 0
    .RowSel = .row
    .ColSel = .Cols - 1
    .CellFontItalic = bGeloescht
    
    .col = .FixedCols
    .RowSel = .row
    .ColSel = .Cols - 1
    If (bGeloescht) Then
        .CellBackColor = vbGrayText
    Else
        .CellBackColor = vbWhite
    End If
    .FillStyle = flexFillSingle
    .Redraw = True
    
    .col = .FixedCols
    .ColSel = .col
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
Dim aRow%, aCol%, rInd%
Dim RkLaufNr&, lColor&
Dim h$, KalkText$, DirektWerte$
Static aRkLaufNr&, aFlexRow%

KeinRowColChange% = True
Call opBereich.HighlightZeile(NurNormalMachen)
KeinRowColChange% = False

'With flxarbeit(0)
'    If (.SelectionMode = flexSelectionFree) Then
'        If (NurNormalMachen%) Then
'            .HighLight = flexHighlightNever
'
'            aRow% = .row
'            aCol% = .col
'
'            If (aFlexRow% < .Rows) Then
'                .FillStyle = flexFillRepeat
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
'                .FillStyle = flexFillSingle
'                .col = aCol%
'            End If
'
'            aRkLaufNr& = -1&
'            aFlexRow% = .row
'            .HighLight = flexHighlightWithFocus
'        Else
'            RkLaufNr& = Val(.TextMatrix(.row, 3))
'            If (RkLaufNr& <> aRkLaufNr&) Or (aFlexRow% <> .row) Then
'
'                .HighLight = flexHighlightNever
'                KeinRowColChange% = True
'
'                aRow% = .row
'                aCol% = .col
'
'                .FillStyle = flexFillRepeat
'
'                If (aFlexRow% < .Rows) Then
'                    .row = aFlexRow%
'                    If (para.Newline) Then
'                        .col = 0
'                        lColor = .CellBackColor
'                        .col = 2
'                        .ColSel = .Cols - 1
'                        .CellBackColor = lColor 'vbWhite
'                    Else
'                        .col = 0
'                        .ColSel = .Cols - 1
'                        .CellForeColor = .ForeColor
'                    End If
'                    .row = aRow%
'                End If
'
'                If (para.Newline) Then
'                    .col = .FixedCols   ' 2
'                    .ColSel = .Cols - 1
'                    .CellBackColor = RGB(232, 217, 172)
'                Else
'                    .col = 0
'                    .ColSel = .Cols - 1
'                    .CellForeColor = wpara.FarbeAktZeile
'                End If
'
'                .FillStyle = flexFillSingle
'                .col = aCol%
'
'                Call AuswahlKurzInfo
'
'                aRkLaufNr& = RkLaufNr&
'                aFlexRow% = .row
'                .HighLight = flexHighlightWithFocus
'
'                KeinRowColChange% = False
'            End If
'
'        End If
'
'    '    .col = 0
'    '    .ColSel = .Cols - 1
'
'    End If
'End With

Call DefErrPop
End Sub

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

Private Sub NeuesDatumBis()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("NeuesDatumBis")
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
Dim sDatum$, sDatum2$

sDatum$ = ""
Do
    sDatum$ = Trim(MyInputBox("Neues 'GültigBis'-Datum für ALLE Sonderpreis-Artikel (TTMMJJ):", "Sonderpreis-Artikel", sDatum$))
    If (sDatum$ = "") Then
        Call DefErrPop: Exit Sub
    End If
    
    If (iDate(sDatum$) > 0) Then
        Exit Do
    End If
Loop
sDatum2 = Left(sDatum, 2) + "." + Mid(sDatum, 3, 2) + ".20" + Mid(sDatum, 5, 2)
If (MessageBox("'GültigBis'-Datum für ALLE Sonderpreis-Artikel auf " + sDatum2 + " stellen?", vbQuestion Or vbYesNo Or vbDefaultButton2) <> vbYes) Then
    Call DefErrPop: Exit Sub
End If

SQLStr$ = "UPDATE SonderPreise SET GültigBis='" + sDatum2 + "'"
Call Artikel.ActiveConn.Execute(SQLStr, lRecs, adExecuteNoRecords)

Call EinlesenSonderPreise

Call DefErrPop
End Sub

