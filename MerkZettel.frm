VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "msflxgrd.ocx"
Object = "{6B7E6392-850A-101B-AFC0-4210102A8DA7}#1.3#0"; "COMCTL32.OCX"
Object = "{FE0065C0-1B7B-11CF-9D53-00AA003C9CB6}#1.1#0"; "COMCT232.OCX"
Begin VB.Form frmMerkzettel 
   Caption         =   "Merkzettel"
   ClientHeight    =   7200
   ClientLeft      =   60
   ClientTop       =   720
   ClientWidth     =   12735
   BeginProperty Font 
      Name            =   "Arial"
      Size            =   9.75
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "MerkZettel.frx":0000
   KeyPreview      =   -1  'True
   LinkMode        =   1  'Quelle
   LinkTopic       =   "Fernsteuerung"
   ScaleHeight     =   7200
   ScaleWidth      =   12735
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
      Left            =   11160
      ScaleHeight     =   360
      ScaleWidth      =   1095
      TabIndex        =   23
      TabStop         =   0   'False
      Top             =   120
      Visible         =   0   'False
      Width           =   1095
   End
   Begin VB.PictureBox picTemp 
      Height          =   375
      Left            =   11280
      ScaleHeight     =   315
      ScaleWidth      =   915
      TabIndex        =   22
      TabStop         =   0   'False
      Top             =   2400
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.ListBox lstSortierung 
      Height          =   300
      Left            =   5640
      Sorted          =   -1  'True
      TabIndex        =   21
      Top             =   0
      Visible         =   0   'False
      Width           =   855
   End
   Begin VB.PictureBox picAnimationBack 
      Appearance      =   0  '2D
      BackColor       =   &H80000018&
      ForeColor       =   &H80000008&
      Height          =   2400
      Left            =   2400
      ScaleHeight     =   2370
      ScaleWidth      =   5625
      TabIndex        =   15
      Top             =   2160
      Visible         =   0   'False
      Width           =   5655
      Begin ComCtl2.Animation aniAnimation 
         Height          =   1095
         Left            =   2280
         TabIndex        =   16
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
         TabIndex        =   17
         Top             =   180
         Width           =   5355
      End
   End
   Begin VB.PictureBox picSave 
      Height          =   615
      Left            =   4080
      ScaleHeight     =   555
      ScaleWidth      =   435
      TabIndex        =   12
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
      TabIndex        =   3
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
         TabIndex        =   4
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
      TabIndex        =   5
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
      TabIndex        =   2
      TabStop         =   0   'False
      Top             =   840
      Visible         =   0   'False
      Width           =   10695
      Begin VB.TextBox txtMatchcode 
         Height          =   375
         Left            =   2520
         TabIndex        =   1
         Top             =   120
         Width           =   2175
      End
      Begin VB.PictureBox picBestellWerte 
         AutoRedraw      =   -1  'True
         Height          =   615
         Left            =   960
         ScaleHeight     =   555
         ScaleWidth      =   1035
         TabIndex        =   14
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
         TabIndex        =   10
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
         TabIndex        =   11
         TabStop         =   0   'False
         Top             =   5400
         Width           =   1200
      End
      Begin MSFlexGridLib.MSFlexGrid flxarbeit 
         Height          =   3960
         Index           =   0
         Left            =   240
         TabIndex        =   6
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
         TabIndex        =   8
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
         TabIndex        =   13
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
      Begin VB.TextBox txtFlexBack 
         Height          =   615
         Left            =   6120
         TabIndex        =   18
         Text            =   "Text1"
         Top             =   120
         Width           =   1935
      End
      Begin VB.Label lblAnzahlWert 
         Alignment       =   1  'Rechts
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
         Left            =   5520
         TabIndex        =   20
         Top             =   0
         Width           =   615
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
         Left            =   4920
         TabIndex        =   19
         Top             =   0
         Width           =   615
      End
      Begin VB.Label lblMatchcode 
         Caption         =   "&Name/Pzn"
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
         Left            =   0
         TabIndex        =   0
         Top             =   0
         Width           =   1935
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
         Left            =   0
         TabIndex        =   7
         Top             =   240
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
         TabIndex        =   9
         Top             =   270
         Width           =   9615
      End
   End
   Begin ComctlLib.ImageList imgToolbar 
      Index           =   2
      Left            =   11760
      Top             =   600
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      MaskColor       =   12632256
      _Version        =   327682
   End
   Begin ComctlLib.ImageList imgToolbar 
      Index           =   4
      Left            =   11760
      Top             =   1800
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      MaskColor       =   12632256
      _Version        =   327682
   End
   Begin ComctlLib.ImageList imgToolbar 
      Index           =   3
      Left            =   11760
      Top             =   1200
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
            Picture         =   "MerkZettel.frx":0442
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MerkZettel.frx":06D4
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MerkZettel.frx":09EE
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MerkZettel.frx":0B00
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MerkZettel.frx":0D92
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MerkZettel.frx":1024
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MerkZettel.frx":133E
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MerkZettel.frx":15D0
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MerkZettel.frx":18EA
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MerkZettel.frx":1B7C
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MerkZettel.frx":1E0E
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MerkZettel.frx":2128
            Key             =   ""
         EndProperty
         BeginProperty ListImage13 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MerkZettel.frx":2442
            Key             =   ""
         EndProperty
         BeginProperty ListImage14 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MerkZettel.frx":26D4
            Key             =   ""
         EndProperty
         BeginProperty ListImage15 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MerkZettel.frx":29EE
            Key             =   ""
         EndProperty
         BeginProperty ListImage16 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MerkZettel.frx":2C80
            Key             =   ""
         EndProperty
         BeginProperty ListImage17 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MerkZettel.frx":2F12
            Key             =   ""
         EndProperty
         BeginProperty ListImage18 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MerkZettel.frx":322C
            Key             =   ""
         EndProperty
         BeginProperty ListImage19 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MerkZettel.frx":34BE
            Key             =   ""
         EndProperty
         BeginProperty ListImage20 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MerkZettel.frx":3750
            Key             =   ""
         EndProperty
         BeginProperty ListImage21 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MerkZettel.frx":39E2
            Key             =   ""
         EndProperty
         BeginProperty ListImage22 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MerkZettel.frx":3CFC
            Key             =   ""
         EndProperty
         BeginProperty ListImage23 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MerkZettel.frx":4016
            Key             =   ""
         EndProperty
         BeginProperty ListImage24 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MerkZettel.frx":4330
            Key             =   ""
         EndProperty
         BeginProperty ListImage25 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MerkZettel.frx":464A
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
            Picture         =   "MerkZettel.frx":4964
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MerkZettel.frx":4A76
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MerkZettel.frx":4D08
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MerkZettel.frx":4E1A
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MerkZettel.frx":50AC
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MerkZettel.frx":533E
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MerkZettel.frx":55D0
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MerkZettel.frx":5862
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MerkZettel.frx":5B7C
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MerkZettel.frx":5E0E
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MerkZettel.frx":60A0
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MerkZettel.frx":63BA
            Key             =   ""
         EndProperty
         BeginProperty ListImage13 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MerkZettel.frx":66D4
            Key             =   ""
         EndProperty
         BeginProperty ListImage14 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MerkZettel.frx":6966
            Key             =   ""
         EndProperty
         BeginProperty ListImage15 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MerkZettel.frx":6C80
            Key             =   ""
         EndProperty
         BeginProperty ListImage16 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MerkZettel.frx":6F12
            Key             =   ""
         EndProperty
         BeginProperty ListImage17 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MerkZettel.frx":71A4
            Key             =   ""
         EndProperty
         BeginProperty ListImage18 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MerkZettel.frx":74BE
            Key             =   ""
         EndProperty
         BeginProperty ListImage19 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MerkZettel.frx":75D0
            Key             =   ""
         EndProperty
         BeginProperty ListImage20 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MerkZettel.frx":76E2
            Key             =   ""
         EndProperty
         BeginProperty ListImage21 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MerkZettel.frx":77F4
            Key             =   ""
         EndProperty
         BeginProperty ListImage22 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MerkZettel.frx":7B0E
            Key             =   ""
         EndProperty
         BeginProperty ListImage23 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MerkZettel.frx":7E28
            Key             =   ""
         EndProperty
         BeginProperty ListImage24 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MerkZettel.frx":8142
            Key             =   ""
         EndProperty
         BeginProperty ListImage25 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MerkZettel.frx":845C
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
         Caption         =   "&Auf Lager nehmen"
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
         Caption         =   "Al&te Eintragungen entfernen"
         Index           =   10
         Shortcut        =   +{F3}
      End
      Begin VB.Menu mnuBearbeitenInd 
         Caption         =   "La&gernde Artikel entfernen"
         Index           =   11
         Shortcut        =   +{F4}
      End
      Begin VB.Menu mnuBearbeitenInd 
         Caption         =   "S&tatistik"
         Index           =   12
         Shortcut        =   +{F5}
      End
      Begin VB.Menu mnuBearbeitenInd 
         Caption         =   "Liste 'Auf Lager genommen'"
         Index           =   13
         Shortcut        =   +{F6}
      End
      Begin VB.Menu mnuBearbeitenInd 
         Caption         =   ""
         Index           =   14
         Shortcut        =   +{F7}
      End
      Begin VB.Menu mnuBearbeitenInd 
         Caption         =   ""
         Index           =   15
         Shortcut        =   +{F8}
      End
      Begin VB.Menu mnuBearbeitenInd 
         Caption         =   "Eingabe &wiederholen"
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
Attribute VB_Name = "frmMerkzettel"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Const INI_SECTION = "Kontrollen"
Const INFO_SECTION = "Infobereich Kontrollen"

'Private Type AusgabeStruct
'    pzn As String * 7
'    Name As String * 128
'    Geloescht As Byte
'    ZusatzTextKz As Byte
'    LagerKz As Byte
'    DSnummer As Long
'    Verweis As Long
'    Bookmark As Variant
'End Type
Private Type AusgabeStruct
    Name As String * 200 '80
    DSnummer As Long
    Verweis As Long
    LagerKz As Byte
    pzn As Long
    Bookmark As Variant
    Key As String * 38  '10
    ZusatzTextKz As Byte
    BesorgtKz As Byte
    Geloescht As Byte
End Type

Dim Ausgabe() As AusgabeStruct

Dim WithEvents opToolbar As clsToolbar
Attribute opToolbar.VB_VarHelpID = -1
Dim opBereich As clsOpBereiche
Dim InfoMain As clsInfoBereich

'Dim InRowColChange%
Dim HochfahrenAktiv%
Dim ProgrammModus%
    
Dim KundenDB As Database
Dim KundenRec As Recordset
Dim KundenDbOk%

Dim KundenSQL%
'Public KundenConn As New adodb.Connection
Dim KundenAdoRec As New ADODB.Recordset

Dim KundenMdb As clsKundenMdb
Dim KundenAdoDB As clsKundenDB

'Dim MerkzettelBookmarks() As Variant

Dim ArtikelStatistik%

Dim AnzAnzeige%
Dim MaxAnzeige%

Dim LoeschModus%
Dim LoeschBisDatum As Date

Dim AnzLblAnzahl%

Dim ErstOk%

Dim MatchConn As ADODB.Connection
Dim MatchDB$

'Dim MerkzettelRec2 As New ADODB.Recordset

Dim MusterSucheBreak As Boolean
Dim InMusterSuche As Boolean
Dim InMatchcodeBlättern As Boolean

Dim Muster As String
Dim Packung As Integer
Dim SuchNGr As String
Dim herst As String
Dim MusterSuche As Boolean
Dim MusterAnf As String
Dim MusterName As String

'Dim iWarteMaske%
'Dim iAbbruch%

Dim SqlTaxeSuch$

Dim ErsterSortierName$
Dim SelectStr$, CountStr$

Dim MerkzettelModus%

Private Const DefErrModul = "MERKZETTEL.FRM"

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

Call opBereich.WechselModus(NeuerModus)
txtMatchcode.Enabled = (NeuerModus = 0)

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

If (ActiveControl.Name = txtMatchcode.Name) Then
    Unload Me
Else
    txtMatchcode.SetFocus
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

Private Sub flxarbeit_DragDrop(index As Integer, Source As Control, x As Single, y As Single)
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
Call opToolbar.Move(flxarbeit(index), picBack(index), Source, x, y)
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

Private Sub flxInfo_DragDrop(index As Integer, Source As Control, x As Single, y As Single)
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
Call opToolbar.Move(flxInfo(index), picBack(index), Source, x, y)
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

On Error Resume Next
If (index = 0) Then
    txtFlexBack.SetFocus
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
        flxInfo(0).row = 1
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

StammdatenPzn$ = ""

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

h$ = "1717"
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


AnzLblAnzahl% = 2

Load lblAnzahl(1)
Load lblAnzahlWert(1)

lblAnzahl(0).Caption = "Eintragungen"
lblAnzahlWert(0).Caption = String(10, "9")
lblAnzahl(1).Caption = "gelöscht"
lblAnzahlWert(1).Caption = String(10, "9")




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
opBereich.ArbeitLeerzeileOben = True
opBereich.ArbeitWasDarunter = False
opBereich.InfoTitel = False
opBereich.InfoZusatz = ArtikelStatistik%
opBereich.InfoAnzZeilen = InfoMain.AnzInfoZeilen
opBereich.AnzahlButtons = 0 '-2

mnuZusatzInfo.Checked = ArtikelStatistik%

Set KundenMdb = New clsKundenMdb
Set KundenAdoDB = New clsKundenDB


KundenDbOk% = 0
If (para.Land = "D") Or (Dir("KunBezug.mdb") <> "") Then
    KundenSQL = KundenAdoDB.DBvorhanden
    If (KundenSQL) Then
        KundenDbOk = KundenAdoDB.OpenDB
    End If
    
    If (KundenDbOk = 0) Then
        KundenSQL = 0

        KundenDbOk% = True
        h$ = KundenMdb.DateiName
        Set KundenDB = KundenMdb.OpenDatenbank(h$, False, False)
        Set KundenRec = KundenDB.OpenRecordset("Kunden", dbOpenTable)
        KundenRec.index = "KundenNr"
    End If
Else
    kund.OpenDatei
    kundzus.OpenDatei
    kundText.OpenDatei
    kundBezug.OpenDatei
End If
    
ProgrammModus% = 0
MerkzettelModus = 0

With flxarbeit(0)
    .Cols = 13       '18
    .Rows = 2
    .FixedRows = 1
'    .FormatString = "|^" + Chr$(214) + "|<PZN||<Name|>Menge|^Meh|^BestDat|^LieferDat|>LM|<Lieferant|<Zusatz|>KNr|<Kurz|>Aep|+|"
    .FormatString = "+|<PZN|<Name|>Menge|^Meh|^LieferDat|>LM|<Lieferant|<Zusatz|>EK|>KNr|<Kurz|"
    
    .SelectionMode = flexSelectionByRow
    .HighLight = flexHighlightNever
End With
        
mnuBearbeitenInd(MENU_F3).Enabled = True    'False
mnuBearbeitenInd(MENU_F4).Enabled = False
mnuBearbeitenInd(MENU_F7).Enabled = False
mnuBearbeitenInd(MENU_F9).Enabled = False
mnuBearbeitenInd(MENU_SF3).Enabled = True
mnuBearbeitenInd(MENU_SF4).Enabled = True
'mnuBearbeitenInd(MENU_SF6).Enabled = False
mnuBearbeitenInd(MENU_SF7).Enabled = False
mnuBearbeitenInd(MENU_SF8).Enabled = False
For i% = 0 To 7
    cmdToolbar(i% + 1).Enabled = mnuBearbeitenInd(i%).Enabled
Next i%
For i% = 8 To 15
    cmdToolbar(i% + 1).Enabled = mnuBearbeitenInd(i% + 1).Enabled
Next i%

If (para.Newline) Then
    mnuToolbar.Visible = False
    mnuNlToolbar.Visible = True
    mnuNlToolbarInd(opToolbar.Size).Checked = True
End If


'mnuBearbeitenZusatzInd(0).Caption = "Alte Eintragungen aus Merkzettel entfernen"
'mnuBearbeitenZusatzInd(0).Enabled = True
'Load mnuBearbeitenZusatzInd(1)
'mnuBearbeitenZusatzInd(1).Caption = "Lagernde Artikel aus Merkzettel entfernen"
'mnuBearbeitenZusatzInd(1).Enabled = True


Call WechselModus(1)
Call WechselModus(0)

Call InitAnimation

On Error Resume Next
MerkzettelRec.Close

SQLStr = "SELECT TOP (1) * FROM Lieferungen"
MerkzettelRec.Open SQLStr, Artikel.ActiveConn
'On Error Resume Next
h = MerkzettelRec.Fields("LöschKz").Name
If (Err) Then
    SQLStr = "ALTER TABLE Lieferungen ADD LöschKz TinyInt NULL DEFAULT 0"
    Call Artikel.ActiveConn.Execute(SQLStr, lRecs, adExecuteNoRecords)
    SQLStr = "UPDATE Lieferungen SET LöschKz=0"
    Call Artikel.ActiveConn.Execute(SQLStr, lRecs, adExecuteNoRecords)
    Err.Clear
End If
MerkzettelRec.Close
On Error GoTo DefErr


HochfahrenAktiv% = False
picBack(0).Visible = True

ErstOk% = True

Call WheelHook(Me.hWnd)

Call DefErrPop
End Sub

Private Sub Form_Unload(Cancel As Integer)
Call WheelUnHook(Me.hWnd)
End Sub

Private Sub lblarbeit_DragDrop(index As Integer, Source As Control, x As Single, y As Single)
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
Call opToolbar.Move(lblArbeit(index), picBack(index), Source, x, y)
Call DefErrPop
End Sub

Private Sub lblInfo_DragDrop(index As Integer, Source As Control, x As Single, y As Single)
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
Call opToolbar.Move(lblInfo(index), picBack(index), Source, x, y)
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
    pzn$ = .TextMatrix(.row, 1)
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
            With flxarbeit(0)
                StammdatenPzn$ = .TextMatrix(.row, 1)
            End With
            Unload Me
        End If
    
    Case MENU_F3
        MerkzettelModus = (MerkzettelModus + 1) Mod 2

        mnuBearbeitenInd(MENU_F3).Enabled = True
        mnuBearbeitenInd(MENU_F4).Enabled = False
        mnuBearbeitenInd(MENU_F5).Enabled = (MerkzettelModus = 0)
        mnuBearbeitenInd(MENU_F7).Enabled = False
        mnuBearbeitenInd(MENU_SF3).Enabled = (MerkzettelModus = 0)
        mnuBearbeitenInd(MENU_SF4).Enabled = (MerkzettelModus = 0)
        mnuBearbeitenInd(MENU_SF6).Enabled = (MerkzettelModus = 0)
        mnuBearbeitenInd(MENU_SF7).Enabled = False
        mnuBearbeitenInd(MENU_SF8).Enabled = False
        For i% = 0 To 7
            cmdToolbar(i% + 1).Enabled = mnuBearbeitenInd(i%).Enabled
        Next i%
        For i% = 8 To 15
            cmdToolbar(i% + 1).Enabled = mnuBearbeitenInd(i% + 1).Enabled
        Next i%

        
        h$ = RTrim(UCase(txtMatchcode.text))
        If (Left$(h$, 1) = "#") Then h$ = Mid$(h$, 2)
        erg% = SuchArtikel%(h$, opBereich.ArbeitAnzZeilen)
    
    Case MENU_F5
        If (ProgrammModus% = 1) Then
            If (ActiveControl.Name = flxInfo(0).Name) Then
                Call InfoMain.LoescheInfoBelegung(flxInfo(0).row, (flxInfo(0).col - 1) \ 2)
                opBereich.InfoAnzZeilen = InfoMain.AnzInfoZeilen
                Call opBereich.RefreshBereich
                Call ZeigeInfo
            End If
        Else
            Call LoescheMerkzettelZeile
            Call NaechsteMerkzettelZeile
        End If
        
    Case MENU_F6
'        If (para.Newline) Then
'            frmnlDruckParam.Show 1
'        Else
            frmDruckParam.Show 1
'        End If
    
    Case MENU_F7
        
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
        LoeschModus% = 0
        Call LoescheMerkzettel
        
    Case MENU_SF4
        LoeschModus% = 1
        Call LoescheMerkzettel
    
    Case MENU_SF5
        Call ZeigeStatistik(StammdatenPzn$)
        
    Case MENU_SF6
        Call DruckeListeAufLagerGenommen
    
    Case MENU_SF7
    
    Case MENU_SF8

    Case MENU_SF9
        txtMatchcode.SetFocus
        cmdOk(0).Value = True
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

LoeschModus% = index
Call LoescheMerkzettel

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

With txtMatchcode
'    .text = Chr$(1)
    .SetFocus
End With
cmdOk(0).Value = True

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

Private Sub picBack_DragDrop(index As Integer, Source As Control, x As Single, y As Single)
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
Call opToolbar.Move(picBack(index), picBack(index), Source, x, y)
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
Dim row%, col%, erg%
Dim h$

If (ProgrammModus% = 1) Then
    If (ActiveControl.Name = txtFlexBack.Name) Then
    ElseIf (ActiveControl.Name = flxInfo(0).Name) Then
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
'    Call EditSatz
    With flxarbeit(0)
        StammdatenPzn$ = .TextMatrix(.row, 1)
    End With
    Unload Me
ElseIf (ActiveControl.Name = txtMatchcode.Name) Then
    h$ = RTrim(UCase(txtMatchcode.text))
    If (Left$(h$, 1) = "#") Then h$ = Mid$(h$, 2)
    erg% = SuchArtikel%(h$, opBereich.ArbeitAnzZeilen)
'    If (Asc(h$) < 32) Then
'        txtMatchcode.text = ""
'    End If
ElseIf (ActiveControl.Name = txtFlexBack.Name) Then
    With flxarbeit(0)
        StammdatenPzn$ = .TextMatrix(.row, 1)
        StammdatenPzn$ = PznString(Ausgabe(.row - 1).pzn)
    End With
    Unload Me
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
pzn$ = RTrim$(flxarbeit(0).TextMatrix(row%, 1))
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

opToolbar.ShowToolbar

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
Dim i%, gef%, erg%
Dim ch$
        
'txtMatchcode.text = SearchLetter$
'txtMatchcode.SetFocus
'cmdOk(0).Value = True

erg% = SuchArtikel%(UCase(SearchLetter$), opBereich.ArbeitAnzZeilen)

'gef% = -1
'With flxarbeit(0)
'    For i% = (.row + 1) To (.Rows - 1)
'        ch$ = Left$(.TextMatrix(i%, 4), 1)
'        If (ch$ = SearchLetter$) Then
'            gef% = i%
'            Exit For
'        End If
'    Next i%
'
'    If (gef% < 0) Then
'        For i% = 1 To (.row - 1)
'            ch$ = Left$(.TextMatrix(i%, 4), 1)
'            If (ch$ = SearchLetter$) Then
'                gef% = i%
'                Exit For
'            End If
'        Next i%
'    End If
'
'    If (gef% > 0) Then
''        Call HighlightZeile(True)
'        .row = gef%
'        .col = 0
'        .ColSel = .Cols - 1
'
'        If (.row < .TopRow) Then
'            .TopRow = .row
'        Else
'            If (.row >= (.TopRow + opBereich.ArbeitAnzZeilen - 2)) Then
'                .TopRow = .row - opBereich.ArbeitAnzZeilen + 2
'            End If
'    '        While ((.row - .TopRow) >= (ParentBereich.ArbeitAnzZeilen - 1))
'    '            .TopRow = .TopRow + 1
'    '        Wend
'        End If
''        Call HighlightZeile
'        Call FormKurzInfo
'    End If
'End With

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
        If (TextWidth(String(90, "X")) < .Width) Then
            Exit For
        End If
    Next i%
    .Font.Size = Font.Size

    Font.Bold = True
    
'    .ColWidth(0) = 0
'    .ColWidth(1) = 0    'TextWidth(String(2, "X"))
'    .ColWidth(2) = TextWidth(String(7, "9"))
'    .ColWidth(3) = 0
'    .ColWidth(4) = 0
'    .ColWidth(5) = TextWidth(String(6, "9"))
'    .ColWidth(6) = TextWidth(String(3, "X"))
'    .ColWidth(7) = 0    'TextWidth("99.99.9999")
'    .ColWidth(8) = TextWidth("99.99.9999")
'    .ColWidth(9) = TextWidth(String(5, "9"))
'    .ColWidth(10) = TextWidth(String(7, "X"))
'    .ColWidth(11) = 0   'TextWidth(String(7, "X"))
'    .ColWidth(12) = 0   'TextWidth("999999")
'    .ColWidth(13) = 0   'TextWidth(String(7, "X"))
'    .ColWidth(14) = 0   'TextWidth(String(7, "9"))
'    .ColWidth(15) = TextWidth(String(1, "X"))
'    .ColWidth(16) = 0
'    .ColWidth(.Cols - 1) = wpara.FrmScrollHeight
    
    .ColWidth(0) = TextWidth(String(1, "X"))
    .ColWidth(1) = TextWidth(String(8, "9"))
    .ColWidth(2) = 0
    .ColWidth(3) = TextWidth(String(6, "9"))
    .ColWidth(4) = TextWidth(String(3, "X"))
    .ColWidth(5) = TextWidth("99.99.9999")
    .ColWidth(6) = TextWidth(String(5, "9"))
    .ColWidth(7) = TextWidth(String(7, "X"))
    .ColWidth(8) = TextWidth(String(7, "X"))
    .ColWidth(9) = TextWidth(String(7, "X"))
    .ColWidth(10) = TextWidth(String(5, "9"))
    .ColWidth(11) = TextWidth(String(7, "X"))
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
'    .ColWidth(4) = iColWidth%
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
Dim i%, spBreite%

On Error Resume Next

ReDim Preserve Ausgabe(opBereich.ArbeitAnzZeilen - 1)
AnzAnzeige% = opBereich.ArbeitAnzZeilen - 1
MaxAnzeige% = opBereich.ArbeitAnzZeilen

With lblMatchcode
    .Left = wpara.LinksX
    .Top = wpara.TitelY   'FlexY%
End With
With txtMatchcode
    .Left = lblMatchcode.Left + lblMatchcode.Width + 150
    .Top = lblMatchcode.Top + (lblMatchcode.Height - .Height) / 2
End With

txtFlexBack.Top = flxarbeit(0).Top + 15
txtFlexBack.Left = flxarbeit(0).Left
 

With lblAnzahlWert(0)
    .Left = Me.ScaleWidth - wpara.LinksX - .Width
    .Top = lblMatchcode.Top - 45
End With
For i% = 1 To (AnzLblAnzahl% - 1)
    With lblAnzahlWert(i%)
        .Left = lblAnzahlWert(i% - 1).Left
        .Top = lblAnzahlWert(i% - 1).Top + lblAnzahlWert(i% - 1).Height
    End With
Next i%

With lblAnzahl(0)
    .Left = lblAnzahlWert(0).Left - .Width - 150
    .Top = lblMatchcode.Top - 45
End With
For i% = 1 To (AnzLblAnzahl% - 1)
    With lblAnzahl(i%)
        .Left = lblAnzahl(i% - 1).Left
        .Top = lblAnzahl(i% - 1).Top + lblAnzahl(i% - 1).Height
    End With
Next i%

If (para.Newline) Then
    With txtMatchcode
'        .Appearance = 0
        .BackColor = vbWhite
        If (.Appearance = 1) Then
            Call wpara.ControlBorderless(txtMatchcode, 2, 2)
        Else
            Call wpara.ControlBorderless(txtMatchcode, 1, 1)
        End If
    End With
    With picBack(0)
        .ForeColor = RGB(180, 180, 180) ' vbWhite
        .FillStyle = vbSolid
        .FillColor = vbWhite
        RoundRect .hdc, (txtMatchcode.Left - 60) / Screen.TwipsPerPixelX, (txtMatchcode.Top - 30) / Screen.TwipsPerPixelY, (txtMatchcode.Left + txtMatchcode.Width + 60) / Screen.TwipsPerPixelX, (txtMatchcode.Top + txtMatchcode.Height + 15) / Screen.TwipsPerPixelY, 10, 10
    End With

'    With tabStammdaten
'        .Left = .Left + wpara.NlFlexBackY
'        .Top = .Top + wpara.NlFlexBackY
'    End With
End If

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
lblMatchcode.BackColor = wpara.FarbeArbeit

For i% = 0 To (AnzLblAnzahl% - 1)
    lblAnzahl(i%).BackColor = wpara.FarbeArbeit
    lblAnzahlWert(i%).BackColor = wpara.FarbeArbeit
Next i%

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

'Function MachMerkzettelZeile$()
''DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
'Call DefErrFnc("MachMerkzettelZeile$")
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
'Dim i%, j%, Lief%, l%, row%, col%, iBold%, iItalic%, xAktiv%
'Dim bLm%, bLief%, bGeloescht%
'Dim lBack&, lKuNr&
'Dim h$, h2$, s$, LiefName$, ArtName$, ArtMenge$, ArtMeh$, zusatz$, KontrollChar$, sKurz$
'Dim SQLStr$, ZusInfo$, bPzn$, bText$, bFlag$, bBestDatum$, bLieferDatum$, sAep$
'Dim ret$
'
''KeinRowColChange% = True
'
'bPzn$ = MerkzettelDAORec!pzn
'bText$ = MerkzettelDAORec!txt
'bGeloescht% = MerkzettelDAORec!loesch
'bLm% = MerkzettelDAORec!lm
'bLief% = MerkzettelDAORec!Lief
'
'bBestDatum$ = Format(MerkzettelDAORec!BestellDatum, "dd.mm.yy")
'bLieferDatum$ = Format(MerkzettelDAORec!LieferDatum, "dd.mm.yy")
'
'LiefName$ = ""
'If (LieferantenDbOk) Then
'    h2 = ""
'    SQLStr$ = "SELECT * FROM Lieferanten WHERE LiefNr =" + Str$(bLief)
'    LieferantenRec.Open SQLStr, Lieferanten.ActiveConn
'    If (LieferantenRec.RecordCount <> 0) Then
'        h2$ = CheckNullStr(LieferantenRec!kurz)
'    End If
'    LieferantenRec.Close
'    If (Trim(h2$) = "") Or (Asc(Left$(h2$, 1)) < 32) Then
'        h2$ = Format(bLief%, "0")
'    End If
'    LiefName$ = h2$
'ElseIf (bLief% > 0) And (bLief% <= lif.AnzRec) Then
'    lif.GetRecord (bLief% + 1)
'    h2$ = lif.kurz
'    If (Trim(h2$) = "") Or (Asc(Left$(h2$, 1)) < 32) Then
'        h2$ = Format(bLief%, "0")
'    End If
'    LiefName$ = h2$
'End If
'
'If (bPzn$ = "9999999") Then
'    h$ = RTrim$(bText$)
'    Call OemToChar(h$, h$)
'    ArtName$ = h$
'    ArtMenge$ = ""
'    ArtMeh$ = ""
'Else
'    h$ = RTrim(Left$(bText$, 34))
'    Call OemToChar(h$, h$)
'    l% = Len(h$)
'    xAktiv% = False
'    For j% = l% To 2 Step -1
'        h2$ = Mid$(h$, j%, 1)
'        If (h2$ = " ") Then Exit For
'        If (xAktiv%) And (InStr("0123456789", h2$) <= 0) Then Exit For
'        If (InStr("xX", h2$) > 0) Then xAktiv% = True
'    Next j%
'    If (j% > 2) Then
'        ArtName$ = Left$(h$, j%)
'        ArtMenge$ = Mid$(h$, j% + 1)
'    Else
'        ArtName$ = h$
'        ArtMenge$ = ""
'    End If
'    ArtMeh$ = Mid$(bText$, 35)
'End If
'
'zusatz$ = ""
'If (bLm% = 0) Then
'    zusatz$ = zusatz$ + "Anfrage "
'End If
'If (bGeloescht%) Then
'    zusatz$ = "Gelöscht"
'End If
'
'KontrollChar$ = " "
''If (bFlag$ = "*") Then
''    KontrollChar$ = Chr$(214)
''End If
'
'ZusInfo$ = ""
'If (bPzn$ <> "") And (bPzn$ <> "9999999") Then
'    FabsErrf% = arttext.IndexSearch(0, bPzn$, FabsRecno&)
'    If (FabsErrf% = 0) Then
'        ZusInfo$ = "+"
'    End If
'End If
'
'sAep$ = ""
''If (bPzn$ <> "9999999") Then
''    SQLStr$ = "SELECT * FROM TAXE WHERE PZN = " + bPzn$
''    Set TaxeRec = TaxeDB.OpenRecordset(SQLStr$)
''    If (TaxeRec.EOF = False) Then
''        sAep$ = Format(TaxeRec!EK / 100, "0.00")
''    End If
''End If
'
'
''With flxarbeit(0)
''
''    col% = .col
''
''    iItalic% = False
''    lBack& = vbButtonFace
''
''    If (bGeloescht%) Then
''        lBack& = wpara.FarbeDunklerBereich  ' FarbeGray& 'vbGrayText
''        iItalic% = True
''    End If
''
''    .FillStyle = flexFillRepeat
''    .col = 0
''    .ColSel = .Cols - 1
''    .CellFontItalic = iItalic%
''    .CellBackColor = lBack&
''    .FillStyle = flexFillSingle
''
''    .col = 1
''    .CellFontName = "Symbol"
''
''    row% = .row
''    .TextMatrix(row%, 0) = bPzn$
''    .TextMatrix(row%, 1) = KontrollChar$
''    .TextMatrix(row%, 2) = bPzn$
''    .TextMatrix(row%, 3) = ""   'Format(lRecno&, "0")
''    .TextMatrix(row%, 4) = ArtName$
''    .TextMatrix(row%, 5) = ArtMenge$
''    .TextMatrix(row%, 6) = ArtMeh$
''    .TextMatrix(row%, 7) = bBestDatum$
''    .TextMatrix(row%, 8) = bLieferDatum$
''    .TextMatrix(row%, 9) = Format(bLm%, "0")
''    .TextMatrix(row%, 10) = LiefName$
''    .TextMatrix(row%, 11) = zusatz$
''    .TextMatrix(row%, 12) = sAep$
''    .TextMatrix(row%, 13) = ZusInfo$
''    .TextMatrix(row%, 14) = bFlag$
''
''    .col = col%
''End With
'
'ret$ = bPzn$
'ret$ = ret$ + vbTab + KontrollChar$
'ret$ = ret$ + vbTab + bPzn$
'ret$ = ret$ + vbTab + ""
'ret$ = ret$ + vbTab + ArtName$
'ret$ = ret$ + vbTab + ArtMenge$
'ret$ = ret$ + vbTab + ArtMeh$
'ret$ = ret$ + vbTab + bBestDatum$
'ret$ = ret$ + vbTab + bLieferDatum$
'ret$ = ret$ + vbTab + Format(bLm%, "0")
'ret$ = ret$ + vbTab + LiefName$
'ret$ = ret$ + vbTab + zusatz$
'
'lKuNr = CheckNullLong(MerkzettelDAORec!KuNr)
'sKurz$ = ""
'If (KundenDbOk) Then
'    SQLStr$ = "SELECT * FROM Kunden WHERE KundenNr =" + Str$(lKuNr)
'    Set KundenRec = KundenDB.OpenRecordset(SQLStr)
'    If (KundenRec.EOF = False) Then
'        sKurz = CheckNullStr(KundenRec!kurz)
'    End If
'Else
'    kund.GetRecord (lKuNr + 1)
'    sKurz = Trim(kund.kurz)
'End If
'If (lKuNr > 0) Then
'    ret$ = ret$ + vbTab + CStr(lKuNr)
'    ret$ = ret$ + vbTab + sKurz$
'Else
'    ret$ = ret$ + vbTab
'    ret$ = ret$ + vbTab
'End If
'
'ret$ = ret$ + vbTab + sAep$
'ret$ = ret$ + vbTab + ZusInfo$
'ret$ = ret$ + vbTab + bFlag$
'ret$ = ret$ + vbTab
'
'MachMerkzettelZeile$ = ret$
'
''KeinRowColChange% = False
'
'Call DefErrPop
'End Function
Function MachMerkzettelZeile$(Optional iZusatzTextKz% = 0)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("MachMerkzettelZeile$")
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
Dim i%, j%, Lief%, l%, row%, col%, iBold%, iItalic%, xAktiv%
Dim bLm%, bLief%, bGeloescht%
Dim lBack&, lKuNr&
Dim dEK#
Dim h$, h2$, s$, LiefName$, ArtName$, ArtMenge$, ArtMeh$, zusatz$, KontrollChar$, sKurz$
Dim SQLStr$, ZusInfo$, bPzn$, bText$, bFlag$, bBestDatum$, bLieferDatum$, sAep$
Dim ret$
Dim MerkzettelRec2 As New ADODB.Recordset

dEK = 0
lKuNr = 0
LiefName$ = ""

bPzn$ = PznString(MerkzettelRec!pzn2)
If (MerkzettelModus = 0) Then
    bLm% = CheckNullLong(MerkzettelRec!lm)
    'bLm% = MerkzettelRec!AbgabeMenge
    bLief% = CheckNullLong(MerkzettelRec!LiefNr)
    'bLief% = MerkzettelRec!link
    'bGeloescht% = MerkzettelRec!LöschKz
    
    bLieferDatum$ = Format(MerkzettelRec!BelegDatum, "dd.mm.yy")
    'bLieferDatum$ = Format(MerkzettelRec!datum, "dd.mm.yy")
    
    If (bLief > 0) Then
        If (LieferantenDbOk) Then
            h2 = " "
            SQLStr$ = "SELECT * FROM Lieferanten WHERE LiefNr =" + Str$(bLief)
            LieferantenRec.Open SQLStr, Lieferanten.ActiveConn
            If (LieferantenRec.RecordCount <> 0) Then
                h2$ = CheckNullStr(LieferantenRec!kurz)
            End If
            LieferantenRec.Close
            If (Trim(h2$) = "") Or (Asc(Left$(h2$, 1)) < 32) Then
                h2$ = Format(bLief%, "0")
            End If
            LiefName$ = h2$
        ElseIf (bLief% > 0) And (bLief% <= lif.AnzRec) Then
            lif.GetRecord (bLief% + 1)
            h2$ = lif.kurz
            If (Trim(h2$) = "") Or (Asc(Left$(h2$, 1)) < 32) Then
                h2$ = Format(bLief%, "0")
            End If
            LiefName$ = h2$
        End If
    End If
    
    dEK = CheckNullDouble(MerkzettelRec!NNAEP)
    lKuNr = CheckNullLong(MerkzettelRec!KuNr)
Else
    bLm% = CheckNullLong(MerkzettelRec!AbgabeMenge)
    bLief% = 0
    bLieferDatum$ = Format(MerkzettelRec!datum, "dd.mm.yy")
End If

zusatz$ = ""
If (bLm% = 0) Then
    zusatz$ = zusatz$ + "Anfrage "
End If
If (bGeloescht%) Then
    zusatz$ = "Gelöscht"
End If

ZusInfo$ = ""
If (iZusatzTextKz = 2) Then
    ZusInfo$ = "+"
End If
    
ret$ = ZusInfo
ret$ = ret$ + vbTab + bPzn$
ret$ = ret$ + vbTab + MerkzettelRec!Name
ret$ = ret$ + vbTab + MerkzettelRec!menge
ret$ = ret$ + vbTab + MerkzettelRec!einheit
ret$ = ret$ + vbTab + bLieferDatum$
ret$ = ret$ + vbTab + Format(bLm%, "0")
ret$ = ret$ + vbTab + LiefName$
ret$ = ret$ + vbTab + zusatz

ret$ = ret$ + vbTab
If (dEK > 0) Then
    ret = ret + Format(dEK, "## ##0.00")
End If

sKurz$ = ""
If (lKuNr > 0) Then
    If (KundenDbOk) Then
        SQLStr$ = "SELECT * FROM Kunden WHERE KundenNr =" + Str$(lKuNr)
        If (KundenSQL) Then
            On Error Resume Next
            KundenAdoRec.Close
            Err.Clear
            On Error GoTo DefErr
            KundenAdoRec.Open SQLStr, KundenAdoDB.ActiveConn
            If (KundenAdoRec.EOF = False) Then
                sKurz = CheckNullStr(KundenAdoRec!kurz)
            End If
        Else
            Set KundenRec = KundenDB.OpenRecordset(SQLStr)
            If (KundenRec.EOF = False) Then
                sKurz = CheckNullStr(KundenRec!kurz)
            End If
        End If
    Else
        kund.GetRecord (lKuNr + 1)
        sKurz = Trim(kund.kurz)
    End If
End If
If (lKuNr > 0) Then
    ret$ = ret$ + vbTab + CStr(lKuNr)
    ret$ = ret$ + vbTab + sKurz$
Else
    ret$ = ret$ + vbTab
    ret$ = ret$ + vbTab
End If
ret$ = ret$ + vbTab

MachMerkzettelZeile$ = ret$

Call DefErrPop
End Function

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

Sub NaechsteMerkzettelZeile()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("NaechsteMerkzettelZeile")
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

'With flxarbeit(0)
'    If (.row < .Rows - 1) Then
'        .row = .row + 1
'        If (.TopRow + opBereich.ArbeitAnzZeilen - 1 <= .row) Then
'            .TopRow = .row
'        End If
'    End If
'    .col = 0
'    .ColSel = .Cols - 1
'End With

Call AuswahlRowChange(vbKeyDown)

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

'ZeilenWechsel% = False
'
'With flxarbeit(0)
'    If (NurNormalMachen%) Then
''        .HighLight = flexHighlightNever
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
''        .HighLight = flexHighlightWithFocus
'        KeinRowColChange% = False
'    Else
'        RkLaufNr& = Val(.TextMatrix(.row, 3))
'        If (RkLaufNr& <> aRkLaufNr&) Or (aFlexRow% <> .row) Then
'
''            .HighLight = flexHighlightNever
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
'
'            aRkLaufNr& = RkLaufNr&
'            aFlexRow% = .row
''            .HighLight = flexHighlightWithFocus
'
'            KeinRowColChange% = False
'
'            ZeilenWechsel% = True
'        End If
'
'    End If
'
'    .col = 0
'    .ColSel = .Cols - 1
'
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

Call GeloeschteWeg

If (KundenDbOk%) Then
    If (KundenSQL) Then
        KundenAdoDB.CloseDB
    Else
        KundenDB.Close
    End If
'    KunBezugDB.Close
Else
    kund.CloseDatei
    kundzus.CloseDatei
    kundText.CloseDatei
    kundBezug.CloseDatei
End If
Set KundenMdb = Nothing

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

Sub LoescheMerkzettel()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("LoescheMerkzettel")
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
Dim i%, iErg%, bLoesch%, MitFrage%, gef%
Dim lRecno&
Dim sDatum$, pzn$, h$

'If (MerkzettelDAORec.RecordCount = 0) Then
'    Call DefErrPop: Exit Sub
'End If

txtMatchcode.text = Chr$(1)
txtMatchcode.SetFocus
cmdOk(0).Value = True

If (LoeschModus% = 0) Then
    sDatum$ = ""
    Do
        sDatum$ = Trim(MyInputBox("Alle Merkzettel-Eintragungen löschen mit Bestelldatum bis inkl.", "Löschen des Merkzettels", sDatum$))
        If (sDatum$ = "") Then
            Call DefErrPop: Exit Sub
        End If
        
        If (Len(sDatum$) < 6) Then
            sDatum$ = Right$("000000" + sDatum$, 6)
        End If
        
        If (iDate(sDatum$) > 0) Then
            Exit Do
        End If
    Loop
    
    LoeschBisDatum = MakeDateStr(iDate(sDatum$))
End If

'MitFrage% = (MessageBox("Einzelbestätigung bei jedem passenden Eintrag ?", vbQuestion Or vbYesNo Or vbDefaultButton1) = vbYes)
MitFrage = 0

'Set MerkzettelDAORec = MerkzettelDB.OpenRecordset("Merkzettel", dbOpenTable)
'MerkzettelDAORec.index = "Txt"

If (MitFrage%) Then
    Call LoescheMerkzettelMitFragen
Else
    FortschrittModus% = 3
    frmFortschritt.Show 1
End If

txtMatchcode.text = ""  'Chr$(1)
txtMatchcode.SetFocus
cmdOk(0).Value = True

'With flxarbeit(0)
'    .HighLight = flexHighlightAlways
'    .TopRow = .FixedRows
'    For i% = 1 To (.Rows - 1)
'        MerkzettelDAORec.Bookmark = MerkzettelBookmarks(i%)
'        bLoesch% = MerkzettelDAORec!loesch
'        If (bLoesch% = 0) Then
'            gef% = 0
'            If (LoeschModus% = 0) Then
'                gef% = (DateDiff("d", LoeschBisDatum, MerkzettelDAORec!BestellDatum) <= 0)
'            Else
'                pzn$ = MerkzettelDAORec!pzn
'                If (Val(pzn$) > 0) And (pzn$ <> "9999999") Then
'                    FabsErrf% = ast.IndexSearch(0, pzn$, FabsRecno&)
'                    gef% = (FabsErrf% = 0)
'                End If
'            End If
'            If (gef%) Then
'                .row = i%
'                If (.row >= (.TopRow + opBereich.ArbeitAnzZeilen - 2)) Then
'                    .TopRow = .row - opBereich.ArbeitAnzZeilen + 2
'                End If
'                .col = 0
'                .ColSel = .Cols - 1
'                .HighLight = flexHighlightAlways
'
'                iErg% = vbYes
'                If (MitFrage%) Then
'                    iErg% = MsgBox("Unterlegten Eintrag löschen ?", vbQuestion Or vbYesNoCancel Or vbDefaultButton1)
'                End If
'                If (iErg% = vbYes) Then
'                    MerkzettelDAORec.Edit
'                    bLoesch% = MerkzettelDAORec!loesch
'                    bLoesch% = 1
'                    MerkzettelDAORec!loesch = bLoesch%
'                    MerkzettelDAORec.Update
'                    Call ZeigeMerkzettelZeile
'                ElseIf (iErg% = vbNo) Then
'                Else
'                    Exit For
'                End If
'            End If
'        End If
'    Next i%
'    .HighLight = flexHighlightWithFocus
'End With

Call DefErrPop
End Sub

Sub LoescheMerkzettelMitFragen()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("LoescheMerkzettelMitFragen")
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
Dim i%, j%, gef%, bLoesch%, iErg%, row%
Dim ErstMax&, AnzGef&
Dim pzn$, h$
Dim iBookmark As Variant

MerkzettelDAORec.MoveLast
ErstMax& = MerkzettelDAORec.RecordCount

MerkzettelDAORec.MoveFirst
Do
    If (MerkzettelDAORec.EOF) Then
        Exit Do
    End If
    
    iBookmark = MerkzettelDAORec.Bookmark
    
    bLoesch% = MerkzettelDAORec!loesch
    If (bLoesch% = 0) Then
        gef% = 0
        If (LoeschModus% = 0) Then
            gef% = (DateDiff("d", LoeschBisDatum, MerkzettelDAORec!BestellDatum) <= 0)
        Else
            pzn$ = MerkzettelDAORec!pzn
            If (Val(pzn$) > 0) And (pzn$ <> "9999999") Then
                FabsErrf% = ast.IndexSearch(0, pzn$, FabsRecno&)
                gef% = (FabsErrf% = 0)
            End If
        End If
        If (gef%) Then
            Call SuchArtikelTrue(0)
            MerkzettelDAORec.Bookmark = iBookmark
            With flxarbeit(0)
                .HighLight = flexHighlightAlways
                .row = 1
                .col = 0
                .ColSel = .Cols - 1
            End With
            
            iErg% = MessageBox("Unterlegten Eintrag löschen ?", vbQuestion Or vbYesNoCancel Or vbDefaultButton1)
            If (iErg% = vbYes) Then
                gef% = True
            ElseIf (iErg% = vbNo) Then
                gef% = 0
            Else
                Exit Do
            End If
        End If
        If (gef%) Then
            MerkzettelDAORec.Edit
            MerkzettelDAORec!loesch = 1
            MerkzettelDAORec.Update
            
            Call ZeigeMerkzettelZeile(0)
        End If
    End If
    
    
    MerkzettelDAORec.MoveNext
Loop

Call DefErrPop
End Sub

Sub LoescheMerkzettelOhneFragen()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("LoescheMerkzettelOhneFragen")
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
Dim gef%, bLoesch%
Dim i&, ErstMax&, AnzGef&
Dim Prozent!, StartZeit!, Dauer!, GesamtDauer!, RestDauer!
Dim pzn$, h$

''''''''''
SelectStr$ = "SELECT *,Artikel.Pzn AS Pzn2 FROM "
'SelectStr = SelectStr + MatchDB + " LEFT JOIN Abgaben ON Artikel.Pzn=Abgaben.Pzn"
SelectStr = SelectStr + MatchDB + " LEFT JOIN Lieferungen ON Artikel.Pzn=Lieferungen.Pzn"
SelectStr = SelectStr + " WHERE LagerKz=0 AND NOT(Lieferungen.PZN IS NULL)"

CountStr$ = "SELECT COUNT(*) AS AnzDS FROM "
'CountStr = CountStr + MatchDB + " LEFT JOIN Abgaben ON Artikel.Pzn=Abgaben.Pzn"
CountStr = CountStr + MatchDB + " LEFT JOIN Lieferungen ON Artikel.Pzn=Lieferungen.Pzn"
CountStr = CountStr + " WHERE LagerKz=0 AND NOT(Lieferungen.PZN IS NULL)"
    
ErstMax = 0
MerkzettelRec2.Open CountStr$, MatchConn ' TaxeAdoDB1.ActiveConn
If Not (MerkzettelRec2.EOF) Then
    ErstMax = CheckNullLong(MerkzettelRec2!AnzDS)
End If
MerkzettelRec2.Close
    
On Error Resume Next
MerkzettelRec.Close
On Error GoTo DefErr
SQLStr = SelectStr + " ORDER BY SortierName, BelegDatum DESC"
MerkzettelRec.Open SQLStr$, MatchConn, CursorType:=adOpenKeyset, LockType:=adLockOptimistic

'MerkzettelDAORec.MoveLast
'ErstMax& = MerkzettelDAORec.RecordCount

frmFortschritt!prgBestVors.Max = ErstMax&
StartZeit! = Timer
AnzGef& = 0
i& = 0

MerkzettelRec.MoveFirst
Do
    If (MerkzettelRec.EOF) Then
        Exit Do
    End If
    
    bLoesch% = CheckNullLong(MerkzettelRec!LöschKz)
    If (bLoesch% = 0) Then
        gef% = 0
        If (LoeschModus% = 0) Then
'            gef% = (DateDiff("d", LoeschBisDatum, MerkzettelRec!datum) <= 0)
            gef% = (DateDiff("d", LoeschBisDatum, MerkzettelRec!BelegDatum) <= 0)
        Else
            pzn$ = PznString(MerkzettelRec!pzn2)
            SQLStr$ = "SELECT * FROM Artikel WHERE PZN = " + pzn$
            SQLStr = SQLStr + " AND LagerKz=1"
            FabsErrf = Artikel.OpenRecordset(MerkzettelRec2, SQLStr)
            gef = Not (MerkzettelRec2.EOF)
            MerkzettelRec2.Close

'            If (Val(pzn$) > 0) And (pzn$ <> "9999999") Then
'                FabsErrf% = ast.IndexSearch(0, pzn$, FabsRecno&)
'                gef% = (FabsErrf% = 0)
'            End If
        End If
        If (gef%) Then
            MerkzettelRec!LöschKz = 1
            MerkzettelRec.Update
            AnzGef& = AnzGef& + 1
        End If
    End If
    
    i& = i& + 1
    
    If (i& Mod 100 = 0) Then
        frmFortschritt!lblBestVorsStatusWert(0).Caption = i&
        frmFortschritt!lblBestVorsStatusWert(1).Caption = AnzGef&
        Dauer! = Timer - StartZeit!
        frmFortschritt!lblBestVorsDauerWert(0).Caption = Format$(Dauer! \ 60, "##0") + ":" + Format$(Dauer! Mod 60, "00")
        Prozent! = (i& / ErstMax&) * 100!
        If (Prozent! > 0) Then
            GesamtDauer! = (Dauer! / Prozent!) * 100!
        Else
            GesamtDauer! = Dauer!
        End If
        RestDauer! = GesamtDauer! - Dauer!
        frmFortschritt!lblBestVorsDauerWert(1).Caption = Format$(RestDauer! \ 60, "##0") + ":" + Format$(RestDauer! Mod 60, "00")
        frmFortschritt!prgBestVors.Value = i&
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
    
    MerkzettelRec.MoveNext
Loop
MerkzettelRec.Close

Call DefErrPop
End Sub

Sub LoescheMerkzettelZeile()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("LoescheMerkzettelZeile")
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
'Dim lRecno&
'Dim bFlag$
Dim bLoesch%
Dim lRecs&

''With flxarbeit(0)
''    lRecno& = xVal(.TextMatrix(.row, 3))
''    BESORGT.GetRecord (lRecno& + 1)
''    bFlag$ = BESORGT.Flag
''    If (bFlag$ = "#") Then
''        bFlag$ = " "
''    Else
''        bFlag$ = "#"
''    End If
''    BESORGT.Flag = bFlag$
''    BESORGT.PutRecord (lRecno& + 1)
''    Call ZeigeMerkzettelZeile(lRecno&)
''End With
'
'With flxarbeit(0)
'    MerkzettelDAORec.Bookmark = Ausgabe(.row - 1).Bookmark
'    MerkzettelDAORec.Edit
'    bLoesch% = MerkzettelDAORec!loesch
'    bLoesch% = (bLoesch% + 1) Mod 2
'    MerkzettelDAORec!loesch = bLoesch%
'    MerkzettelDAORec.Update
'    Call ZeigeMerkzettelZeile(.row - 1)
'End With
With flxarbeit(0)
    MerkzettelRec.Bookmark = Ausgabe(.row - 1).Bookmark
    bLoesch% = MerkzettelRec!LöschKz
    bLoesch% = (bLoesch% + 1) Mod 2
'    SQLStr = "UPDATE Abgaben SET LöschKz=" + CStr(bLoesch)
'    SQLStr = SQLStr + " WHERE Id=" + CStr(MerkzettelRec!Id)
'    Call Artikel.ActiveConn.Execute(SQLStr, lRecs&, adExecuteNoRecords)
'    Ausgabe(.row - 1).Geloescht = bLoesch
    MerkzettelRec!LöschKz = bLoesch
    MerkzettelRec.Update
    Call ZeigeMerkzettelZeile(.row - 1)
End With
    
Call ZeigeAnzahl

Call DefErrPop
End Sub

Sub GeloeschteWeg()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("GeloeschteWeg")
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
Dim bLoesch%
Dim lRecs&
    
''Set MerkzettelDAORec = MerkzettelDB.OpenRecordset("Merkzettel", dbOpenTable)
''MerkzettelDAORec.index = "Txt"
''
''If (MerkzettelDAORec.RecordCount > 0) Then
''    MerkzettelDAORec.MoveFirst
''    Do
''        If (MerkzettelDAORec.EOF) Then
''            Exit Do
''        End If
''
''        bLoesch% = MerkzettelDAORec!loesch
''        If (bLoesch%) Then
''            MerkzettelDAORec.Delete
''        End If
''
''        MerkzettelDAORec.MoveNext
''    Loop
''End If
'
'If (Artikel.SqlServerDB) Then
'    SQLStr$ = "DELETE Lieferungen WHERE Id IN ("
'Else
'    SQLStr$ = "DELETE * FROM Lieferungen WHERE Id IN ("
'End If
'SQLStr = SQLStr + "SELECT Lieferungen.Id FROM Abgaben LEFT JOIN Lieferungen ON Abgaben.Pzn=Lieferungen.Pzn AND Abgaben.Datum=Lieferungen.BelegDatum AND Abgaben.Link=Lieferungen.LiefNr AND Abgaben.AbgabeMenge=Lieferungen.LM"
'SQLStr = SQLStr + " WHERE Abgaben.LöschKz>0)"
'Call Artikel.ActiveConn.Execute(SQLStr, lRecs, adExecuteNoRecords)
'
'If (Artikel.SqlServerDB) Then
'    SQLStr$ = "DELETE Abgaben WHERE LöschKz>0"
'Else
'    SQLStr$ = "DELETE * FROM Abgaben WHERE LöschKz>0"
'End If
'Call Artikel.ActiveConn.Execute(SQLStr, lRecs, adExecuteNoRecords)
'
'If (Artikel.SqlServerDB) Then
'    SQLStr$ = "DELETE Artikel WHERE Pzn IN ("
'Else
'    SQLStr$ = "DELETE * FROM Artikel WHERE Pzn IN ("
'End If
'SQLStr$ = SQLStr + "SELECT Artikel.Pzn FROM "
'SQLStr = SQLStr + MatchDB + " LEFT JOIN Abgaben ON Artikel.Pzn=Abgaben.Pzn"
'SQLStr = SQLStr + " WHERE LagerKz=0 AND (Abgaben.Pzn IS NULL))"
'Call Artikel.ActiveConn.Execute(SQLStr, lRecs, adExecuteNoRecords)

'SQLStr$ = "DELETE Abgaben WHERE Pzn IN (SELECT DISTINCT PZN FROM Lieferungen WHERE LöschKz=1)"
'Call Artikel.ActiveConn.Execute(SQLStr, lRecs, adExecuteNoRecords)
'SQLStr$ = "DELETE Artikel WHERE Pzn IN (SELECT DISTINCT PZN FROM Lieferungen WHERE LöschKz=1) AND LagerKz=0"
'Call Artikel.ActiveConn.Execute(SQLStr, lRecs, adExecuteNoRecords)
'SQLStr$ = "DELETE Lieferungen WHERE Pzn IN (SELECT DISTINCT PZN FROM Lieferungen WHERE LöschKz=1)"
'Call Artikel.ActiveConn.Execute(SQLStr, lRecs, adExecuteNoRecords)
        
SQLStr$ = "DELETE Lieferungen WHERE LöschKz=1"
Call Artikel.ActiveConn.Execute(SQLStr, lRecs, adExecuteNoRecords)
'SQLStr$ = "DELETE Artikel WHERE Pzn IN (SELECT Artikel.Pzn FROM Artikel LEFT JOIN Lieferungen ON Artikel.Pzn=Lieferungen.Pzn WHERE Lieferungen.Pzn IS NULL AND Artikel.LagerKz=0)"
'Call Artikel.ActiveConn.Execute(SQLStr, lRecs, adExecuteNoRecords)
SQLStr$ = "DELETE Abgaben WHERE Pzn IN (SELECT Abgaben.Pzn FROM Abgaben LEFT JOIN Artikel ON Abgaben.Pzn=Artikel.Pzn WHERE Artikel.Pzn IS NULL)"
Call Artikel.ActiveConn.Execute(SQLStr, lRecs, adExecuteNoRecords)

Call DefErrPop
End Sub

Sub MachMaske()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("MachMaske")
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
Dim i%, j%, erg%, h$, ind%, ind2%, sAnz%, NurLagerndeAktiv%
Dim OrgControl As Control

'If (txtMatchcode.text = "") Then Call DefErrPop: Exit Sub

AnzAnzeige% = opBereich.ArbeitAnzZeilen - 1
MaxAnzeige% = opBereich.ArbeitAnzZeilen
For i% = 1 To (AnzAnzeige% - 1)
    erg% = SuchWeiter%(i% - 1, True)
    If (erg%) Then
        Call Umspeichern(i%)
    Else
        AnzAnzeige% = i%
        Exit For
    End If
Next i%

Set OrgControl = ActiveControl
Call AuswahlBefüllen
OrgControl.SetFocus
With flxarbeit(0)
    .row = 1
    .ColSel = .Cols - 1
End With

Call DefErrPop
End Sub

Sub AuswahlBefüllen()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("AuswahlBefüllen")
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
Dim i%, j%, k%, ind%, AltRow%, AltCol%, AnzArbeitCols%, OrgCols%, iKz%, aFontBold%
Dim Suc&
Dim h$

On Error Resume Next

With flxarbeit(0)
    KeinRowColChange% = True

    txtFlexBack.Visible = False
    .Visible = False
    AltRow% = .row
    AltCol% = .col
    
    .Rows = AnzAnzeige% + 1
    
    For i% = 1 To AnzAnzeige%
        h$ = Ausgabe(i% - 1).Name
        For j% = 0 To .Cols - 2
            ind% = InStr(h$, vbTab)
            .TextMatrix(i%, j%) = Left$(h$, ind% - 1)
            h$ = Mid$(h$, ind% + 1)
        Next j%
        .TextMatrix(i%, .Cols - 1) = RTrim$(h$)
    Next i%
        
    .row = 1
    .col = .Cols - 1
    h$ = .CellFontName
    
    
    .FillStyle = flexFillRepeat
    For i% = 1 To AnzAnzeige%
        .row = i%
        .col = 0
        .RowSel = .row
        .ColSel = .Cols - 1

        If (Ausgabe(i% - 1).LagerKz = 2) Then
            .CellFontBold = True
        Else
            .CellFontBold = False
        End If
        
        If (Ausgabe(i% - 1).Geloescht) Then
            .CellFontItalic = True
            .CellBackColor = wpara.FarbeDunklerBereich
        Else
            .CellFontItalic = False
            .CellBackColor = vbButtonFace
        End If
    Next i%
    .FillStyle = flexFillSingle
    
    .Rows = AnzAnzeige% + 1
    
    .row = AltRow%
    .col = AltCol%
    .Visible = True
    txtFlexBack.Visible = True
    'Call FormKurzInfo
    KeinRowColChange% = False
End With

Call DefErrPop
End Sub

'Function SuchWeiter%(ind%, Typ%)
''DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
'Call DefErrFnc("SuchWeiter%")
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
'Dim AltRecno&
'Dim h$, AltKey$
'
'SuchWeiter% = False
'
'MerkzettelDAORec.Bookmark = Ausgabe(ind%).Bookmark
'If (Typ%) Then
'    MerkzettelDAORec.MoveNext
'    If (MerkzettelDAORec.EOF = False) Then SuchWeiter% = True
'Else
'    MerkzettelDAORec.MovePrevious
'    If (MerkzettelDAORec.BOF = False) Then SuchWeiter% = True
'End If
'
'Call DefErrPop
'End Function
Function SuchWeiter%(ind%, Typ%)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("SuchWeiter%")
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
Dim aus%
Dim AltRecno&
Dim h$, AltKey$
Dim i%
Dim lptr&, vgl$, AnzDS&, AnzDS2&
Dim SQLStr$, SortierName$
Dim iVariant As Variant

SuchWeiter% = False

aus = 0
'Select Case iMatchModus%
'    Case TAXE_ALPHA, TAXE_MATCH
        MerkzettelRec.Bookmark = Ausgabe(ind%).Bookmark
        
'        Do
'            If (Typ%) Then
'                MatchTaxeRec.MoveNext
'                If (MatchTaxeRec.EOF) Then
'                    Exit Do
'                End If
'            Else
'                MatchTaxeRec.MovePrevious
'                If (MatchTaxeRec.BOF) Then
'                    Exit Do
'                End If
'            End If
'            If (CheckOk(aus)) Then
'                SuchWeiter% = True
'                Exit Do
'            End If
'            If (aus) Then
'                Exit Do
'            End If
'        Loop
''''''''''''''''
        SortierName = Ausgabe(ind).Key
        If (Typ%) Then
            MerkzettelRec.MoveNext
            If (MerkzettelRec.EOF) Then
                SortierName = Ausgabe(0).Key
        '                    SQLStr$ = "SELECT COUNT(*) AS AnzDS FROM TAXE WHERE Komprimiert LIKE '" + SqlTaxeSuch + "%'"
                SQLStr = CountStr + " AND (SortierName>'" + SortierName + "')"
        '                    SQLStr = SQLStr + " ORDER BY SortNameNeu"
                AnzDS = 0
                MerkzettelRec2.Open SQLStr$, MatchConn ' TaxeAdoDB1.ActiveConn
                If Not (MerkzettelRec2.EOF) Then
                    AnzDS = CheckNullLong(MerkzettelRec2!AnzDS)
                End If
                MerkzettelRec2.Close
                
                If (AnzDS >= MaxAnzeige - 1) Then
                    MerkzettelRec.Close
        
        '                        SQLStr$ = "SELECT TOP(" + CStr((MaxRowsArbeit%(1) - 1) * 4) + ")* FROM TAXE WHERE Komprimiert LIKE '" + SqlTaxeSuch + "%'"
                    SQLStr = SelectStr + " AND (SortierName>='" + SortierName + "')"
                    If (MerkzettelModus = 0) Then
                        SQLStr = SQLStr + " ORDER BY SortierName, BelegDatum DESC"
                    Else
                        SQLStr = SQLStr + " ORDER BY SortierName, Datum DESC"
                    End If
                    MerkzettelRec.Open SQLStr$, MatchConn    'TaxeAdoDB1.ActiveConn
        
                    Call Umspeichern(0)
                    Call MachMaske
                    MerkzettelRec.MoveNext
                    SuchWeiter% = True
                End If
            Else
                SuchWeiter% = True
            End If
        Else
            If (Trim(Ausgabe(0).Key) = ErsterSortierName) Then
            Else
                MerkzettelRec.MovePrevious
                If (MerkzettelRec.BOF) Then
                    SortierName = Ausgabe(AnzAnzeige - 1).Key
        '                        SQLStr$ = "SELECT COUNT(*) AS AnzDS FROM TAXE WHERE Komprimiert LIKE '" + SqlTaxeSuch + "%'"
                    SQLStr = CountStr + " AND (SortierName<'" + SortierName + "')"
        '                    SQLStr = SQLStr + " ORDER BY SortNameNeu"
                    AnzDS = 0
                    MerkzettelRec2.Open SQLStr$, MatchConn   'TaxeAdoDB1.ActiveConn
                    If Not (MerkzettelRec2.EOF) Then
                        AnzDS = CheckNullLong(MerkzettelRec2!AnzDS)
                    End If
                    MerkzettelRec2.Close
                    
                    If (AnzDS >= MaxAnzeige - 1) Then
                        MerkzettelRec.Close
        
        '                            SQLStr$ = "SELECT TOP(" + CStr((MaxRowsArbeit%(1) - 1) * 4) + ")* FROM TAXE WHERE Komprimiert LIKE '" + SqlTaxeSuch + "%'"
                        SQLStr = SelectStr + " AND (SortierName<='" + SortierName + "')"
                        SQLStr = SQLStr + " ORDER BY SortierName DESC"
                        MerkzettelRec.Open SQLStr$, MatchConn    'TaxeAdoDB1.ActiveConn
                        
                        AnzDS2 = (MaxAnzeige - 1) * 10
                        If (AnzDS < AnzDS2) Then
                            AnzDS2 = AnzDS
                        End If
        
                        MerkzettelRec.MoveLast
                        SortierName = MerkzettelRec!SortierName
                        MerkzettelRec.Close
                        SQLStr = SelectStr + " AND (SortierName>='" + SortierName + "')"
                        If (MerkzettelModus = 0) Then
                            SQLStr = SQLStr + " ORDER BY SortierName, BelegDatum DESC"
                        Else
                            SQLStr = SQLStr + " ORDER BY SortierName, Datum DESC"
                        End If
                        MerkzettelRec.Open SQLStr$, MatchConn    'TaxeAdoDB1.ActiveConn
                        MerkzettelRec.MoveLast
                        For i = 1 To (AnzAnzeige)
                            MerkzettelRec.MovePrevious
                        Next i
    '                    TaxeRec.Bookmark = AnzDS2 - AnzAnzeige
                        Call Umspeichern(0)
                        Call MachMaske
                        MerkzettelRec.MovePrevious
                        SuchWeiter% = True
                    End If
                Else
                    SuchWeiter% = True
                End If
            End If
        End If
    

''''''''''''''''
'    Case LAGER_MATCH
'        AltRecno& = Ausgabe(ind%).Bookmark
'        AltKey$ = Ausgabe(ind%).key
'        If (Para1.Land <> "D") Then AltKey$ = Left$(AltKey$, StammKeyLen%)
'
'        Do
'            If (Typ%) Then
'                FabsErrf% = Ast1.IndexNext(1, AltRecno&, AltKey$, FabsRecno&)
'            Else
'                FabsErrf% = Ast1.IndexPrevious(1, AltRecno&, AltKey$, FabsRecno&)
'            End If
'            If (FabsErrf% = 0) Then
'                Ast1.GetRecord (FabsRecno& + 1)
'                If (CheckOk(aus)) Then
'                    SuchWeiter% = True
'                    Exit Do
'                End If
'                If (aus) Then
'                    Exit Do
'                End If
'
'                AltRecno& = Ast1.FabsRecno
'                AltKey$ = clsfabs.LastKey(StammKeyLen%)
'            Else
'                Exit Do
'            End If
'        Loop
'End Select

Call DefErrPop
End Function

'Sub Umspeichern(pos%)
''DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
'Call DefErrFnc("Umspeichern")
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
'Dim ind%, ind2%, i%, z%, z1%, z2%, dAnzFields%, IstMerkzettelMdb%
'Dim Lief%
'Dim zu!
'Dim Ek#, VK#
'Dim h$, h2$, char$, zuza$, zusa$, SQLStr$, pzn$, LiefName$
'
'pzn$ = MerkzettelDAORec!pzn
'
'With Ausgabe(pos%)
'
'    .pzn = pzn$
'    .Name = MachMerkzettelZeile$
'
'    .Geloescht = MerkzettelDAORec!loesch
'
'    .Verweis = Len(RTrim(Ausgabe(pos%).Name))
'
'    .LagerKz = 1
'    .ZusatzTextKz = 1
'    If (pzn$ <> "") And (pzn$ <> "9999999") Then
'        FabsErrf% = ass.IndexSearch(0, pzn$, FabsRecno&)
'        If (FabsErrf% = 0) Then
'            .LagerKz = 2
'        End If
'
'        FabsErrf% = arttext.IndexSearch(0, pzn$, FabsRecno&)
'        If (FabsErrf% = 0) Then
'            .ZusatzTextKz = 2
'        End If
'    End If
'
'    .Bookmark = MerkzettelDAORec.Bookmark
'End With
'
'Call DefErrPop
'End Sub

Sub Umspeichern(pos%)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("Umspeichern")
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
Dim ind%, ind2%, i%, z%, z1%, z2%, dAnzFields%, IstMerkzettelMdb%
Dim zu!
Dim h$, h2$, char$, SQLStr$

Ausgabe(pos%).LagerKz = 1
Ausgabe(pos%).ZusatzTextKz = 1
Ausgabe(pos%).BesorgtKz = 1

'Select Case iMatchModus%
'    Case TAXE_ALPHA, TAXE_MATCH
        
        Ausgabe(pos%).pzn = MerkzettelRec!pzn2
        
        h$ = " "
        SQLStr$ = "SELECT * FROM ArtikelInfo WHERE PZN = " + PznString(MerkzettelRec!pzn2)
        MerkzettelRec2.Open SQLStr$, Artikel.ActiveConn
        If (MerkzettelRec2.EOF = False) Then
            Ausgabe(pos%).ZusatzTextKz = 2
            h$ = "+"
        End If
        MerkzettelRec2.Close
        
        Ausgabe(pos%).LagerKz = 0
        If (MerkzettelRec!LagerKz = 0) Then
'            Ausgabe(pos%).BesorgtKz = 2
'            If (Ausgabe(pos%).ZusatzTextKz = 2) Then
'                h$ = "±"
'            Else
'                h$ = "-"
'            End If
        ElseIf (UCase(MerkzettelRec!halt) <> "S") Or (MerkzettelRec!poslag > 0) Then
            Ausgabe(pos%).LagerKz = 2
        End If
        
        Ausgabe(pos%).Name = MachMerkzettelZeile$((Ausgabe(pos%).ZusatzTextKz))
        Ausgabe(pos%).Verweis = Len(RTrim(Ausgabe(pos%).Name))
        
        Ausgabe(pos%).Key = MerkzettelRec!SortierName
        Ausgabe(pos%).Bookmark = MerkzettelRec.Bookmark
            
        Ausgabe(pos%).Geloescht = MerkzettelRec!LöschKz
Call DefErrPop
End Sub

Function SuchArtikel%(Such$, iArbeitAnzzeilen%)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("SuchArtikel%")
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
Dim i%, l%, l2%, ind%, TextSuche%, IstPzn%, LeftLen%, InhMengeFlag%, gef%, IstCode%
Dim InhMenge&, AnzDS&, ll&
Dim SQLStr$, nSuch$, ch$, oMatchModus%, h$, sTabelle2$
Dim iBookmark As Variant

Dim txt$, OrgMatch$

SuchArtikel% = True

h$ = Space$(100)
ll = GetPrivateProfileString("LetzteAktionen", "LieferungenKuNr", h$, h$, 101, CurDir + "\SysManag.ini")
h = Left(h, ll)
If (Val(h) = 0) Then
    Dim AktLieferung$, LastLieferung$
    Dim AktBeleg$, LastBeleg$
    Dim AktId&, LastId&
    Dim AktArt%, LastArt%
    Dim lKuNr&
    
    LastLieferung = ""
    lKuNr = 0
    On Error Resume Next
    ArtikelRec.Close
    Err.Clear
    On Error GoTo DefErr
    SQLStr = "SELECT * FROM Lieferungen ORDER BY Pzn,BelegDatum,LiefNr,LM,RM,NR,RetMenge,Art"
    ArtikelRec.Open SQLStr, Artikel.ActiveConn
    Do
        If (ArtikelRec.EOF) Then
            Exit Do
        End If
    
        AktLieferung = PznString(ArtikelRec!pzn) + Format(ArtikelRec!BelegDatum, "DDMMYY") + Format(ArtikelRec!LiefNr, "000") + Format(ArtikelRec!lm, "000")
        AktLieferung = AktLieferung + Format(ArtikelRec!rm, "000") + Format(ArtikelRec!NR, "000") '+ Format(ArtikelRec!art, "000")
        AktArt = ArtikelRec!art
        AktBeleg = CheckNullStr(ArtikelRec!Beleg)
        AktId = ArtikelRec!Id
    
        If (AktLieferung <> LastLieferung) Then
    '        lKuNr = 0
    '        If (ArtikelRec!art = 0) Then
                lKuNr = ArtikelRec!KuNr
    '        End If
            LastLieferung = AktLieferung
            LastArt = AktArt
            LastBeleg = AktBeleg
            LastId = AktId
        Else
            If (lKuNr > 0) Then
                SQLStr = "UPDATE Lieferungen SET KuNr=" + CStr(lKuNr)
                SQLStr = SQLStr + " WHERE Id=" + CStr(AktId)
                Call Artikel.ActiveConn.Execute(SQLStr, lRecs&, adExecuteNoRecords)
            End If
            SQLStr = "DELETE Lieferungen WHERE Id=" + CStr(LastId)
            Call Artikel.ActiveConn.Execute(SQLStr, lRecs&, adExecuteNoRecords)
        End If
    
        ArtikelRec.MoveNext
    Loop
    ll = WritePrivateProfileString("LetzteAktionen", "LieferungenKuNr", "1", CurDir + "\SysManag.ini")
End If

Call ZeigeAnzahl

Set MatchConn = Artikel.ActiveConn
MatchDB = "Artikel"

If (MerkzettelModus = 0) Then
    sTabelle2 = "Lieferungen"
Else
    sTabelle2 = "Abgaben"
End If

'iOrgSuch$ = Such$
'Such = ""
If (Such$ = "") Then Such$ = Space$(10)
l% = Len(Such$)
If (l% = 8) And (Left$(Such$, 1) = "-") Then Such$ = Mid$(Such$, 2)
If ((l% >= 10) And (((Left$(Such$, 1) = "*") And (Mid$(Such$, l%, 1) = "*")) Or (InStr(Such$, "PZN") > 0))) Then
    nSuch$ = ""
    For i% = 1 To l%
        ch$ = Mid$(Such$, i%, 1)
        If (InStr("0123456789", ch$) > 0) Then
            nSuch$ = nSuch$ + ch$
        End If
    Next i%
    Such$ = nSuch$
End If

Such = Trim(Such)
l% = Len(Such$)

IstCode% = False
If (l% >= 2) Then
    IstCode% = True
    For i% = 1 To l%
        ch$ = Mid$(Such$, i%, 1)
        If (InStr("0123456789", ch$) <= 0) Then
            IstCode% = False
            Exit For
        End If
    Next i%
End If

If (IstCode%) Then
    nSuch$ = Right$(Space$(13) + Such$, 13)
    
    SQLStr$ = "SELECT * FROM Artikel WHERE EAN = '" + SqlPzn(nSuch$) + "'"
    On Error Resume Next
    ArtikelRec.Close
    Err.Clear
    On Error GoTo DefErr
    ArtikelRec.Open SQLStr, Artikel.ActiveConn
    If Not (ArtikelRec.EOF) Then
        Such$ = PznString(ArtikelRec!pzn)
    Else
        If (Len(Such$) > 7) Then Such$ = Mid$(nSuch$, 6, 8)
    End If
    ArtikelRec.Close
    
    On Error Resume Next
    MerkzettelRec.Close
    On Error GoTo 0
    
    On Error Resume Next
    MerkzettelRec2.Close
    On Error GoTo DefErr

    SelectStr$ = "SELECT *,Artikel.Pzn AS Pzn2 FROM Artikel LEFT JOIN " + sTabelle2 + " ON Artikel.Pzn=" + sTabelle2 + ".Pzn"
    SelectStr = SelectStr + " WHERE " + sTabelle2 + ".Pzn=" + SqlPzn(Such) + " AND LagerKz=0"
    If (MerkzettelModus = 0) Then
        SelectStr = SelectStr + " AND LM>0"
    Else
        SelectStr = SelectStr + " AND AbgabeMenge=0"
    End If
    CountStr$ = "SELECT COUNT(*) AS AnzDS FROM Artikel LEFT JOIN " + sTabelle2 + " ON Artikel.Pzn=" + sTabelle2 + ".Pzn"
    CountStr = CountStr + " WHERE " + sTabelle2 + ".Pzn=" + SqlPzn(Such) + " AND LagerKz=0"
    If (MerkzettelModus = 0) Then
        CountStr = CountStr + " AND LM>0"
    Else
        CountStr = CountStr + " AND AbgabeMenge=0"
    End If
    
'    SelectStr$ = "SELECT *,Artikel.Pzn AS Pzn2 FROM Artikel LEFT JOIN Lieferungen ON Artikel.Pzn=Lieferungen.Pzn"
'    SelectStr = SelectStr + " WHERE LagerKz=0"
'    CountStr$ = "SELECT COUNT(*) AS AnzDS FROM Artikel LEFT JOIN Lieferungen ON Artikel.Pzn=Lieferungen.Pzn"
'    CountStr = CountStr + " WHERE LagerKz=0"
    
    AnzDS = 0
    MerkzettelRec2.Open CountStr$, MatchConn ' TaxeAdoDB1.ActiveConn
    If Not (MerkzettelRec2.EOF) Then
        AnzDS = CheckNullLong(MerkzettelRec2!AnzDS)
    End If
    MerkzettelRec2.Close
    
    If (AnzDS > 0) Then
        If (MerkzettelModus = 0) Then
            SQLStr = SelectStr + " ORDER BY SortierName, BelegDatum DESC"
        Else
            SQLStr = SelectStr + " ORDER BY SortierName, Datum DESC"
        End If
'        SQLStr = SQLStr + " ORDER BY SortNr"
        MerkzettelRec.Open SQLStr$, MatchConn, CursorType:=adOpenKeyset, LockType:=adLockOptimistic
        
        If (MerkzettelRec.EOF) Then
            SuchArtikel% = False
        Else
            ErsterSortierName = MerkzettelRec!SortierName
            Call SuchArtikelTrue(0)
'            Call Umspeichern("", 0)
'            ListeSize = AnzDS  'MaxRowsArbeit%(1) - 1
'            AuswahlTyp% = liste 'ALLGEMEIN
        End If
    Else
        SuchArtikel% = False
    End If
    
    Call DefErrPop: Exit Function
End If

''''''''''''''
txt = Such
Packung = 0
SuchNGr = ""
herst = ""
'  AuswahlKZ = ""
MusterName = ""
Muster = ""
MusterSuche = False
MusterAnf = ""
OrgMatch = txt
l% = Len(OrgMatch)
If Right(Trim(txt), 1) = "+" Then
    txt = Trim(txt)
    txt = Left(txt, Len(txt) - 1)
    l% = Len(txt)
End If

For i = 1 To Len(txt)
    If InStr(",#+*", Mid(txt, i, 1)) > 0 Then
        MusterSucheBreak = False
        MusterSuche = True
        Muster = RTrim(Mid(txt, i))
        txt = Left(txt, i - 1)
        MusterAnf = UCase(txt)
        Exit For
    End If
Next i

txt = UCase(txt)
Call MakeTaxeSuch(txt, InhMenge&)
SqlTaxeSuch = txt
    
If MusterSuche Then
    l% = Len(txt)
    Call ZerlegeMuster(Muster, Packung, SuchNGr, herst)
'    WarteMaske = True
End If
  
On Error Resume Next
MerkzettelRec.Close
On Error GoTo 0

On Error Resume Next
MerkzettelRec2.Close
On Error GoTo DefErr

    If (MusterSuche) Then
        SQLStr = "Komprimiert LIKE '" + txt$ + "%"
        If (Muster <> "") Then
            SQLStr = SQLStr + Muster + "%"
        End If
        SQLStr = SQLStr + "'"
        If (Packung > 0) Then
'            SQLStr = SQLStr + " AND (val(menge)=" + CStr(Packung) + ")"
            SQLStr = SQLStr + " AND (StdMenge=" + CStr(Packung) + ")"
        End If
        If (SuchNGr > "") Then
            SQLStr = SQLStr + " AND (NGrösse=" + SuchNGr + ")"
        End If
        If (herst > "") Then
            SQLStr = SQLStr + " AND (Left(HerstellerKB," + CStr(Len(herst)) + ") LIKE '" + herst + "')"
        End If
        
        If (Artikel.SqlServerDB) Then
            SelectStr$ = "SELECT TOP(" + CStr((MaxAnzeige - 1) * 10) + ")*,Artikel.Pzn AS Pzn2 FROM "
        Else
            SelectStr$ = "SELECT TOP " + CStr((MaxAnzeige - 1) * 10) + " *,Artikel.Pzn AS Pzn2 FROM "
        End If
        SelectStr = SelectStr + MatchDB + " LEFT JOIN " + sTabelle2 + " ON Artikel.Pzn=" + sTabelle2 + ".Pzn"
        SelectStr = SelectStr + " WHERE " + SQLStr + " AND LagerKz=0"
        
        CountStr$ = "SELECT COUNT(*) AS AnzDS FROM "
        CountStr = CountStr + MatchDB + " LEFT JOIN " + sTabelle2 + " ON Artikel.Pzn=" + sTabelle2 + ".Pzn"
        CountStr = CountStr + " WHERE " + SQLStr + " AND LagerKz=0"
    Else
        If (Artikel.SqlServerDB) Then
            SelectStr$ = "SELECT TOP(" + CStr((MaxAnzeige - 1) * 10) + ")*,Artikel.Pzn AS Pzn2 FROM "
        Else
            SelectStr$ = "SELECT TOP " + CStr((MaxAnzeige - 1) * 10) + " *,Artikel.Pzn AS Pzn2 FROM "
        End If
        SelectStr = SelectStr + MatchDB + " LEFT JOIN " + sTabelle2 + " ON Artikel.Pzn=" + sTabelle2 + ".Pzn"
        If (Trim(SqlTaxeSuch) <> "") Then
            SelectStr$ = SelectStr + " WHERE Komprimiert LIKE '" + SqlTaxeSuch + "%'"
            SelectStr = SelectStr + " AND LagerKz=0"
            If (MerkzettelModus = 0) Then
                SelectStr = SelectStr + " AND LM>0"
            Else
                SelectStr = SelectStr + " AND AbgabeMenge=0"
            End If
        Else
            SelectStr = SelectStr + " WHERE LagerKz=0"
            If (MerkzettelModus = 0) Then
                SelectStr = SelectStr + " AND LM>0"
            Else
                SelectStr = SelectStr + " AND AbgabeMenge=0"
            End If
        End If
        
        CountStr$ = "SELECT COUNT(*) AS AnzDS FROM "
        CountStr = CountStr + MatchDB + " LEFT JOIN " + sTabelle2 + " ON Artikel.Pzn=" + sTabelle2 + ".Pzn"
        If (Trim(SqlTaxeSuch) <> "") Then
            CountStr$ = CountStr + " WHERE Komprimiert LIKE '" + SqlTaxeSuch + "%'"
            CountStr = CountStr + " AND LagerKz=0"
            If (MerkzettelModus = 0) Then
                CountStr = CountStr + " AND LM>0"
            Else
                CountStr = CountStr + " AND AbgabeMenge=0"
            End If
        Else
            CountStr = CountStr + " WHERE LagerKz=0"
            If (MerkzettelModus = 0) Then
                CountStr = CountStr + " AND LM>0"
            Else
                CountStr = CountStr + " AND AbgabeMenge=0"
            End If
        End If
    End If
    
    AnzDS = 0
    MerkzettelRec2.Open CountStr$, MatchConn ' TaxeAdoDB1.ActiveConn
    If Not (MerkzettelRec2.EOF) Then
        AnzDS = CheckNullLong(MerkzettelRec2!AnzDS)
    End If
    MerkzettelRec2.Close
    
    If (AnzDS > 0) Then
        If (MerkzettelModus = 0) Then
            SQLStr = SelectStr + " ORDER BY SortierName, BelegDatum DESC"
        Else
            SQLStr = SelectStr + " ORDER BY SortierName, Datum DESC"
        End If
'        SQLStr = SQLStr + " ORDER BY SortNr"
        MerkzettelRec.Open SQLStr$, MatchConn, CursorType:=adOpenKeyset, LockType:=adLockOptimistic
        
        If (MerkzettelRec.EOF) Then
            SuchArtikel% = False
        Else
            ErsterSortierName = MerkzettelRec!SortierName
'            Call Umspeichern("", 0)
'            ListeSize = AnzDS  'MaxRowsArbeit%(1) - 1
'            AuswahlTyp% = liste 'ALLGEMEIN
        End If
    Else
        SuchArtikel% = False
    End If
'End If

IstPzn = 0
If (SuchArtikel% = True) Then
    Call SuchArtikelTrue(IstPzn%)
End If
'WarteMaske = 0
'''''''''''''

Call DefErrPop
End Function

Sub SuchArtikelTrue(PznFlag%)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("SuchArtikelTrue")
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
Dim j%, ind%
Dim h$
Dim OrgBookmark As Variant

Call Umspeichern(0)
'Call MachAuswahlGrid
Call RefreshBereichsFlexSpalten

If (PznFlag%) Then
'    OrgBookmark = MerkzettelDAORec.Bookmark
'    MerkzettelDAORec.index = "Txt"
'    MerkzettelDAORec.Bookmark = OrgBookmark
End If

Call MachMaske
flxarbeit(0).Visible = True
txtFlexBack.Visible = True

With flxarbeit(0)
    .row = 1
    .col = 0
    .ColSel = .Cols - 1
    If (ErstOk%) Then
        txtMatchcode.SetFocus
    Else
        .SetFocus
    End If
End With

ErstOk% = 0

Call DefErrPop
End Sub

Private Sub txtFlexBack_GotFocus()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("txtFlexBack_GotFocus")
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

flxarbeit(0).HighLight = flexHighlightAlways

Call DefErrPop
End Sub

Private Sub txtFlexBack_lostFocus()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("txtFlexBack_lostFocus")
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

flxarbeit(0).HighLight = flexHighlightNever

Call DefErrPop
End Sub

Private Sub txtFlexBack_KeyDown(KeyCode As Integer, Shift As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("txtFlexBack_KeyDown")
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
Dim erg%, col%, iLaenge%

Select Case KeyCode
    Case vbKeyUp, vbKeyDown, vbKeyPageUp, vbKeyPageDown
        Call AuswahlRowChange(KeyCode)
        KeyCode = 0
    Case vbKeyLeft
        If (ProgrammModus% = 1) Then
            If (flxarbeit(0).col > 0) Then
                flxarbeit(0).col = flxarbeit(0).col - 1
            End If
        End If
        KeyCode = 0
    Case vbKeyRight
        If (ProgrammModus% = 1) Then
            If (flxarbeit(0).col < flxarbeit(0).Cols - 1) Then
                flxarbeit(0).col = flxarbeit(0).col + 1
            End If
        End If
        KeyCode = 0
End Select

If (ProgrammModus% = 0) Then
    flxarbeit(0).ColSel = flxarbeit(0).Cols - 1
End If

Call DefErrPop
End Sub

Private Sub txtFlexBack_KeyPress(KeyAscii As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("txtFlexBack_KeyPress")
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

If (InStr("ABCDEFGHIJKLMNOPQRSTUVWXYZ", UCase(Chr$(KeyAscii))) > 0) Then
    Call SelectZeile(UCase(Chr$(KeyAscii)))
End If

Call DefErrPop
End Sub

Sub AuswahlRowChange(KeyCode As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("AuswahlRowChange")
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
Dim erg%, i%, j%, h$, ind%, neu%, NurLagerndeAktiv%, sAnz%
    
neu% = True
With flxarbeit(0)
    Select Case KeyCode
        Case vbKeyUp
            If (.row > 1) Then
                .row = .row - 1
                neu% = False
            Else
                erg% = SuchWeiter%(0, False)
                If (erg%) Then
                    GoSub ZeileHinein
                Else
                    .row = 1
                End If
            End If
        Case vbKeyPageUp
            erg% = SuchWeiter%(0, False)
            If (erg%) Then
                For j% = 1 To (opBereich.ArbeitAnzZeilen - 1)
                    GoSub ZeileHinein
                    erg% = SuchWeiter%(0, False)
                    If (erg% = False) Then Exit For
                Next j%
            Else
                .row = 1
            End If
        Case vbKeyDown
            If (.row < .Rows - 1) Then
                .row = .row + 1
                neu% = False
            Else
                erg% = SuchWeiter%(AnzAnzeige% - 1, True)
                If (erg%) Then
                    For i% = 1 To (AnzAnzeige% - 1)
                        Ausgabe(i% - 1) = Ausgabe(i%)
                    Next i%
                    i% = AnzAnzeige% - 1
                    Call Umspeichern(i%)
                Else
                    .row = AnzAnzeige%
                End If
            End If
        Case vbKeyPageDown
            erg% = SuchWeiter%(AnzAnzeige% - 1, True)
            If (erg%) Then
                For j% = 1 To AnzAnzeige%
                    For i% = 1 To (AnzAnzeige% - 1)
                        Ausgabe(i% - 1) = Ausgabe(i%)
                    Next i%
                    i% = AnzAnzeige% - 1
                    Call Umspeichern(i%)
                    erg% = SuchWeiter%(AnzAnzeige% - 1, True)
                    If (erg% = False) Then Exit For
                Next j%
            Else
                .row = AnzAnzeige%
            End If
    End Select

    .col = 0
    .ColSel = .Cols - 1
End With

If (neu% = True) Then Call AuswahlBefüllen
txtFlexBack.SetFocus
Call DefErrPop: Exit Sub

ZeileHinein:
For i% = (opBereich.ArbeitAnzZeilen - 2) To 1 Step -1
    Ausgabe(i%) = Ausgabe(i% - 1)
Next i%
Call Umspeichern(0)
If (AnzAnzeige% < (opBereich.ArbeitAnzZeilen - 1)) Then
    AnzAnzeige% = AnzAnzeige% + 1
    flxarbeit(0).Rows = AnzAnzeige% + 1
End If
Return

Call DefErrPop
End Sub

Private Sub txtMatchcode_GotFocus()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("txtMatchcode_GotFocus")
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

With txtMatchcode
    .SelStart = 0
    .SelLength = Len(.text)
End With

Call DefErrPop
End Sub

Sub ZeigeMerkzettelZeile(pos%)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("ZeigeMerkzettelZeile")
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
Dim j%, ind%
Dim h$

Call Umspeichern(pos%)

With flxarbeit(0)
    h$ = Ausgabe(pos%).Name
    For j% = 0 To .Cols - 2
        ind% = InStr(h$, vbTab)
        .TextMatrix(.row, j%) = Left$(h$, ind% - 1)
        h$ = Mid$(h$, ind% + 1)
    Next j%
    .TextMatrix(.row, .Cols - 1) = RTrim$(h$)
        
    .FillStyle = flexFillRepeat
    If (Ausgabe(pos%).Geloescht) Then
        .CellFontItalic = True
        .CellBackColor = wpara.FarbeDunklerBereich
    Else
        .CellFontItalic = False
        .CellBackColor = vbButtonFace
    End If
    .FillStyle = flexFillSingle
End With

Call DefErrPop
End Sub

Sub ZeigeAnzahl()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("ZeigeAnzahl")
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
Dim lAnz&
Dim SQLStr$
'Dim iRec As Recordset
Dim sRec As New ADODB.Recordset

'Set MerkzettelDAORec = MerkzettelDB.OpenRecordset("Merkzettel", dbOpenTable)
'MerkzettelDAORec.index = "Txt"
'
'lAnz& = MerkzettelDAORec.RecordCount
'If (lAnz& > 0) Then
'    MerkzettelDAORec.MoveLast
'    lAnz& = MerkzettelDAORec.RecordCount
'End If
'lblAnzahl(0).Visible = (lAnz& > 0)
'lblAnzahlWert(0).Visible = (lAnz& > 0)
'lblAnzahlWert(0).Caption = Format(lAnz&, "0")
'
'If (lAnz& > 0) Then
'    SQLStr$ = "SELECT COUNT(Loesch) AS bLoesch FROM Merkzettel WHERE Loesch>0"
'    Set iRec = MerkzettelDB.OpenRecordset(SQLStr$)
'    If (iRec.EOF = False) Then
'        lAnz& = iRec!bLoesch
'    End If
'End If
'lblAnzahl(1).Visible = (lAnz& > 0)
'lblAnzahlWert(1).Visible = (lAnz& > 0)
'lblAnzahlWert(1).Caption = Format(lAnz&, "0")

SQLStr = "SELECT COUNT(*) AS Anz FROM " + "Artikel"
SQLStr = SQLStr + " WHERE LagerKz=0"
sRec.Open SQLStr, Artikel.ActiveConn
If (sRec.RecordCount <> 0) Then
    lAnz& = sRec!anz
End If
sRec.Close
lblAnzahlWert(0).Caption = Format(lAnz&, "0")

lblAnzahl(1).Visible = False
lblAnzahlWert(1).Visible = False
    
Call DefErrPop
End Sub

Function DruckeListeAufLagerGenommen%()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("DruckeListeAufLagerGenommen%")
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
Dim i%, ze%, Erst%, ErstZeile%, MERKZETTEL_LISTE%
Dim h$, h2$, s$, pzn$

h$ = "AusMerkz.DAT"
If (Dir$(h$) = "") Then
    Call DefErrPop: Exit Function
End If

With lstSortierung
    .Clear
    
    MERKZETTEL_LISTE% = FreeFile
    Open h$ For Input As #MERKZETTEL_LISTE%
    Do
        If (EOF(MERKZETTEL_LISTE%)) Then
            Exit Do
        End If
        
        Line Input #MERKZETTEL_LISTE%, s$
        pzn$ = Left$(s$, 8)
        
        SQLStr$ = "SELECT * FROM Artikel WHERE PZN = " + pzn
        SQLStr = SQLStr + " AND LagerKz<>0"
        FabsErrf = Artikel.OpenRecordset(ArtikelRec, SQLStr)
        If Not (ArtikelRec.EOF) Then
            h$ = ast.pzn + vbTab + ast.KurzNeu + vbTab + ast.MengNeu + vbTab + ast.meh + vbTab
            h2$ = Mid$(s$, 9)
            h$ = h$ + Left$(h2, 2) + "." + Mid$(h2$, 3, 2) + "." + Mid$(h2$, 5) + vbTab
        
            h$ = h$ + Format(ass.bm, "0") + vbTab
            h$ = h$ + Format(ass.mm, "0") + vbTab
                    
            .AddItem h$
        End If
    Loop
    Close #MERKZETTEL_LISTE%

    If (.ListCount = 0) Then
        Call DefErrPop: Exit Function
    End If
End With


Call StartAnimation(Me, "Ausdruck wird erstellt ...")

BezugTitel$ = "Aus Merkzettel auf Lager genommen"

BezugKopfTxt$ = ""

AnzDruckSpalten% = 7
ReDim DruckSpalte(AnzDruckSpalten% - 1)

With DruckSpalte(0)
    .Titel = "PZN"
    .TypStr = String$(9, "9")
    .Ausrichtung = "L"
End With
With DruckSpalte(1)
    .Titel = "A R T I K E L"
    .TypStr = String$(30, "X")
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
    .Titel = "AufLagerAm"
    .TypStr = String$(12, "9")
    .Ausrichtung = "R"
End With
With DruckSpalte(5)
    .Titel = "BM"
    .TypStr = String$(10, "9")
    .Ausrichtung = "R"
End With
With DruckSpalte(6)
    .Titel = "MM"
    .TypStr = String$(10, "9")
    .Ausrichtung = "R"
End With
                
Call InitDruckZeile(True)
       

DruckSeite% = 0
ze% = 0
            
Erst% = True
ErstZeile% = True

With lstSortierung
    For i% = 1 To .ListCount
        If (ErstZeile%) Then
            Call DruckBezugKopf
            ErstZeile% = 0
            ze% = 0
        End If
        
        h$ = .List(i% - 1)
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
    Next i%
End With

If (ErstZeile% = 0) Then
    Call DruckFuss(False)
    Printer.EndDoc
End If


Call StopAnimation(Me)

If (MessageBox("Liste löschen?", vbQuestion Or vbYesNo Or vbDefaultButton1) = vbYes) Then
    h$ = "AusMerkz.DAT"
    On Error Resume Next
    Kill h$
    On Error GoTo DefErr
End If

DruckeListeAufLagerGenommen% = Not (ErstZeile%)

Call DefErrPop
End Function

'Function MachMerkzettelDruckZeile$()
''DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
'Call DefErrFnc("MachMerkzettelDruckZeile$")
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
'Dim j%, l%, bLm%, bLief%, xAktiv%, bGeloescht%
'Dim lKuNr&
'Dim ret$, h$, h2$, bPzn$, bText$, bFlag$, bBestDatum$, bLieferDatum$, LiefName$, sKurz$
'Dim ArtName$, ArtMenge$, ArtMeh$, zusatz$, sAep$
'
'bPzn$ = MerkzettelDAORec!pzn
'bText$ = MerkzettelDAORec!txt
'bGeloescht% = MerkzettelDAORec!loesch
'bLm% = MerkzettelDAORec!lm
'bLief% = MerkzettelDAORec!Lief
'
'bBestDatum$ = Format(MerkzettelDAORec!BestellDatum, "dd.mm.yy")
'bLieferDatum$ = Format(MerkzettelDAORec!LieferDatum, "dd.mm.yy")
'
'LiefName$ = ""
'If (LieferantenDbOk) Then
'    h2 = ""
'    SQLStr$ = "SELECT * FROM Lieferanten WHERE LiefNr =" + Str$(bLief)
'    LieferantenRec.Open SQLStr, Lieferanten.ActiveConn
'    If (LieferantenRec.RecordCount <> 0) Then
'        h2$ = CheckNullStr(LieferantenRec!kurz)
'    End If
'    LieferantenRec.Close
'    If (Trim(h2$) = "") Or (Asc(Left$(h2$, 1)) < 32) Then
'        h2$ = Format(bLief%, "0")
'    End If
'    LiefName$ = h2$
'ElseIf (bLief% > 0) And (bLief% <= lif.AnzRec) Then
'    lif.GetRecord (bLief% + 1)
'    h2$ = lif.kurz
'    If (Trim(h2$) = "") Or (Asc(Left$(h2$, 1)) < 32) Then
'        h2$ = Format(bLief%, "0")
'    End If
'    LiefName$ = h2$
'End If
'
'If (bPzn$ = "9999999") Then
'    h$ = RTrim$(bText$)
'    Call OemToChar(h$, h$)
'    ArtName$ = h$
'    ArtMenge$ = ""
'    ArtMeh$ = ""
'Else
'    h$ = RTrim(Left$(bText$, 34))
'    Call OemToChar(h$, h$)
'    l% = Len(h$)
'    xAktiv% = False
'    For j% = l% To 2 Step -1
'        h2$ = Mid$(h$, j%, 1)
'        If (h2$ = " ") Then Exit For
'        If (xAktiv%) And (InStr("0123456789", h2$) <= 0) Then Exit For
'        If (InStr("xX", h2$) > 0) Then xAktiv% = True
'    Next j%
'    If (j% > 2) Then
'        ArtName$ = Left$(h$, j%)
'        ArtMenge$ = Mid$(h$, j% + 1)
'    Else
'        ArtName$ = h$
'        ArtMenge$ = ""
'    End If
'    ArtMeh$ = Mid$(bText$, 35)
'End If
'
'zusatz$ = ""
'If (bLm% = 0) Then
'    zusatz$ = zusatz$ + "Anfrage "
'End If
'If (bGeloescht%) Then
'    zusatz$ = "Gelöscht"
'End If
'
'sAep$ = ""
'If (bPzn$ <> "9999999") Then
'    SQLStr$ = "SELECT * FROM TAXE WHERE PZN = " + SqlPzn(bPzn$)
'    'Set TaxeRec = TaxeDB.OpenRecordset(SQLStr$)
'    On Error Resume Next
'    TaxeRec.Close
'    Err.Clear
'    On Error GoTo DefErr
'    TaxeRec.Open SQLStr, taxeAdoDB.ActiveConn
'    If (TaxeRec.EOF = False) Then
'        sAep$ = Format(TaxeRec!Ek / 100, "0.00")
'    End If
'End If
'
'ret$ = ""
'ret$ = ret$ + bPzn$ + vbTab
'ret$ = ret$ + ArtName$ + vbTab
'ret$ = ret$ + ArtMenge$ + vbTab
'ret$ = ret$ + ArtMeh$ + vbTab
'ret$ = ret$ + bBestDatum$ + vbTab
'ret$ = ret$ + bLieferDatum$ + vbTab
'ret$ = ret$ + Format(bLm%, "0") + vbTab
'ret$ = ret$ + LiefName$ + vbTab
'ret$ = ret$ + zusatz$ + vbTab
'ret$ = ret$ + sAep$ + vbTab
'
'lKuNr = CheckNullLong(MerkzettelDAORec!KuNr)
'sKurz$ = ""
'If (KundenDbOk) Then
'    SQLStr$ = "SELECT * FROM Kunden WHERE KundenNr =" + Str$(lKuNr)
'    Set KundenRec = KundenDB.OpenRecordset(SQLStr)
'    If (KundenRec.EOF = False) Then
'        sKurz = CheckNullStr(KundenRec!kurz)
'    End If
'Else
'    kund.GetRecord (lKuNr + 1)
'    sKurz = Trim(kund.kurz)
'End If
'If (lKuNr > 0) Then
'    ret$ = ret$ + CStr(lKuNr) + vbTab
'    ret$ = ret$ + sKurz$ + vbTab
'Else
'    ret$ = ret$ + vbTab
'    ret$ = ret$ + vbTab
'End If
'
'MachMerkzettelDruckZeile$ = ret$
'
'Call DefErrPop
'End Function

Private Sub picBack_MouseMove(index As Integer, Button As Integer, Shift As Integer, x As Single, y As Single)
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
    If (Abs(x - OrgX) > 15) Or (Abs(y - OrgY) > 15) Then
        OrgX = x
        OrgY = y
        
        Call opToolbar.ShowToolbar
    End If
End If

Call DefErrPop
End Sub

Private Sub flxarbeit_MouseMove(index As Integer, Button As Integer, Shift As Integer, x As Single, y As Single)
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
    If (Abs(x - OrgX) > 15) Or (Abs(y - OrgY) > 15) Then
        OrgX = x
        OrgY = y
        
        Call opToolbar.ShowToolbar
    End If
End If

Call DefErrPop
End Sub

Private Sub picToolbar_MouseDown(Button As Integer, Shift As Integer, x As Single, y As Single)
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
    Call opToolbar.Click(x)
Else
    picToolbar.Drag (vbBeginDrag)
    opToolbar.DragX = x
    opToolbar.DragY = y
End If

Call DefErrPop
End Sub

Private Sub picToolbar_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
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
    If (Abs(x - OrgX) > 15) Or (Abs(y - OrgY) > 15) Then
        OrgX = x
        OrgY = y
        
'        Call opToolbar.ShowToolbar
        Call opToolbar.MouseMove(x)
    End If
End If

Call DefErrPop
End Sub

Sub MakeTaxeSuch(Such$, InhMenge&)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("MakeTaxeSuch")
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

Do
    ind = InStr(Such, " ")
    If (ind > 0) Then
        Such = Left(Such, ind - 1) + Mid(Such, ind + 1)
    Else
        Exit Do
    End If
Loop

Call DefErrPop
End Sub

Sub ZerlegeMuster(Muster As String, Packung As Integer, SuchNGr As String, herst As String)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("ZerlegeMuster")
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
Dim i As Integer, x As Integer

If Left(Muster, 1) = "," Or Left(Muster, 1) = "*" Then Muster = Mid(Muster, 2)
Packung = 0
SuchNGr = ""
herst = ""
i = InStr(Muster, "#")
x = InStr(Muster, "+")
If i > 0 And x > 0 Then
  If i > x Then
    If UCase(Trim(Mid(Muster, i + 1, 1))) = "N" Then
      SuchNGr = UCase(Trim(Mid(Muster, i + 1)))
    Else
      Packung = Val(Mid(Muster, i + 1))
    End If
    Muster = Left(Muster, i - 1)
    herst = Mid(Muster, x + 1)
    Muster = Left(Muster, x - 1)
  Else
    herst = Mid(Muster, x + 1)
    Muster = Left(Muster, x - 1)
    If UCase(Trim(Mid(Muster, i + 1, 1))) = "N" Then
      SuchNGr = UCase(Trim(Mid(Muster, i + 1)))
    Else
      Packung = Val(Mid(Muster, i + 1))
    End If
    Muster = Left(Muster, i - 1)
  End If
ElseIf i > 0 Then
  If UCase(Trim(Mid(Muster, i + 1, 1))) = "N" Then
    SuchNGr = UCase(Trim(Mid(Muster, i + 1)))
  Else
    Packung = Val(Mid(Muster, i + 1))
  End If
  Muster = Left(Muster, i - 1)
ElseIf x > 0 Then
  herst = Mid(Muster, x + 1)
  Muster = Left(Muster, x - 1)
End If
herst = UCase(RTrim(herst))
Muster = UCase(Muster)

Call DefErrPop
End Sub

Function MachMerkzettelDruckZeile$(Typ%)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("MachMerkzettelDruckZeile$")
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
Dim i%, j%, Lief%, l%, row%, col%, iBold%, iItalic%, xAktiv%
Dim bLm%, bLief%, bGeloescht%
Dim lBack&, lKuNr&
Dim dEK#
Dim h$, h2$, s$, LiefName$, ArtName$, ArtMenge$, ArtMeh$, zusatz$, KontrollChar$, sKurz$
Dim SQLStr$, ZusInfo$, bPzn$, bText$, bFlag$, bBestDatum$, bLieferDatum$, sAep$
Dim ret$

bPzn$ = PznString(MerkzettelRec!pzn)
If (Typ = 0) Then
    bLm% = CheckNullLong(MerkzettelRec2!lm)
    bLief% = CheckNullLong(MerkzettelRec2!LiefNr)
    bLieferDatum$ = Format(MerkzettelRec2!BelegDatum, "dd.mm.yy")
    dEK = CheckNullDouble(MerkzettelRec2!NNAEP)
    lKuNr = CheckNullLong(MerkzettelRec2!KuNr)
Else
    bLm% = MerkzettelRec2!AbgabeMenge
    bLief% = 0  'MerkzettelRec!link
    bLieferDatum$ = Format(MerkzettelRec2!datum, "dd.mm.yy")
    dEK = 0
    lKuNr = 0
End If
bGeloescht = 0

LiefName$ = ""
If (bLief > 0) Then
    If (LieferantenDbOk) Then
        h2 = " "
        SQLStr$ = "SELECT * FROM Lieferanten WHERE LiefNr =" + Str$(bLief)
        LieferantenRec.Open SQLStr, Lieferanten.ActiveConn
        If (LieferantenRec.RecordCount <> 0) Then
            h2$ = CheckNullStr(LieferantenRec!kurz)
        End If
        LieferantenRec.Close
        If (Trim(h2$) = "") Or (Asc(Left$(h2$, 1)) < 32) Then
            h2$ = Format(bLief%, "0")
        End If
        LiefName$ = h2$
    ElseIf (bLief% > 0) And (bLief% <= lif.AnzRec) Then
        lif.GetRecord (bLief% + 1)
        h2$ = lif.kurz
        If (Trim(h2$) = "") Or (Asc(Left$(h2$, 1)) < 32) Then
            h2$ = Format(bLief%, "0")
        End If
        LiefName$ = h2$
    End If
End If

zusatz$ = ""
If (bLm% = 0) Then
    zusatz$ = zusatz$ + "Anfrage "
End If
If (bGeloescht%) Then
    zusatz$ = "Gelöscht"
End If
'If Not (IsNull(MerkzettelRec!link)) Then
'    zusatz = Format(MerkzettelRec!link, "0")
'End If

ret$ = ZusInfo
ret$ = ret$ + vbTab + bPzn$
ret$ = ret$ + vbTab + MerkzettelRec!Name
ret$ = ret$ + vbTab + MerkzettelRec!menge
ret$ = ret$ + vbTab + MerkzettelRec!einheit
ret$ = ret$ + vbTab + bLieferDatum$
ret$ = ret$ + vbTab + Format(bLm%, "0")
ret$ = ret$ + vbTab + LiefName$
ret$ = ret$ + vbTab + zusatz

ret$ = ret$ + vbTab
If (dEK > 0) Then
    ret = ret + Format(dEK, "## ##0.00")
End If

'lKuNr = CheckNullLong(MerkzettelRec!KuNr)
sKurz$ = ""
If (lKuNr > 0) Then
    If (KundenDbOk) Then
        SQLStr$ = "SELECT * FROM Kunden WHERE KundenNr =" + Str$(lKuNr)
        If (KundenSQL) Then
            On Error Resume Next
            KundenAdoRec.Close
            Err.Clear
            On Error GoTo DefErr
            KundenAdoRec.Open SQLStr, KundenAdoDB.ActiveConn
            If (KundenAdoRec.EOF = False) Then
                sKurz = CheckNullStr(KundenAdoRec!kurz)
            End If
        Else
            Set KundenRec = KundenDB.OpenRecordset(SQLStr)
            If (KundenRec.EOF = False) Then
                sKurz = CheckNullStr(KundenRec!kurz)
            End If
        End If
    Else
        kund.GetRecord (lKuNr + 1)
        sKurz = Trim(kund.kurz)
    End If
End If
If (lKuNr > 0) Then
    ret$ = ret$ + vbTab + CStr(lKuNr)
    ret$ = ret$ + vbTab + sKurz$
Else
    ret$ = ret$ + vbTab
    ret$ = ret$ + vbTab
End If
ret$ = ret$ + vbTab

MachMerkzettelDruckZeile$ = ret$

Call DefErrPop
End Function


