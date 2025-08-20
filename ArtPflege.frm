VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "msflxgrd.ocx"
Object = "{6B7E6392-850A-101B-AFC0-4210102A8DA7}#1.3#0"; "COMCTL32.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Object = "{FE0065C0-1B7B-11CF-9D53-00AA003C9CB6}#1.1#0"; "COMCT232.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Begin VB.Form frmArtPflege 
   BackColor       =   &H008080FF&
   Caption         =   "Artikel-Datenpflege"
   ClientHeight    =   6690
   ClientLeft      =   60
   ClientTop       =   720
   ClientWidth     =   11625
   BeginProperty Font 
      Name            =   "Arial"
      Size            =   9.75
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "ArtPflege.frx":0000
   KeyPreview      =   -1  'True
   LinkMode        =   1  'Quelle
   LinkTopic       =   "Fernsteuerung"
   ScaleHeight     =   6690
   ScaleWidth      =   11625
   Begin VB.CommandButton cmdDatei 
      Height          =   375
      Index           =   0
      Left            =   8880
      TabIndex        =   22
      TabStop         =   0   'False
      Top             =   120
      Width           =   735
   End
   Begin VB.PictureBox picTemp 
      BorderStyle     =   0  'Kein
      Height          =   375
      Left            =   7440
      ScaleHeight     =   375
      ScaleWidth      =   975
      TabIndex        =   20
      Top             =   240
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.ListBox lstSortierung 
      Height          =   300
      Left            =   5640
      Sorted          =   -1  'True
      TabIndex        =   18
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
      ScaleHeight     =   300
      ScaleWidth      =   1275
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
      Begin TabDlg.SSTab tabF3 
         Height          =   615
         Left            =   6840
         TabIndex        =   21
         Top             =   5040
         Width           =   2775
         _ExtentX        =   4895
         _ExtentY        =   1085
         _Version        =   393216
         TabHeight       =   520
         BackColor       =   2655487
         ForeColor       =   1006847
         TabCaption(0)   =   "Tab 0"
         TabPicture(0)   =   "ArtPflege.frx":030A
         Tab(0).ControlEnabled=   -1  'True
         Tab(0).ControlCount=   0
         TabCaption(1)   =   "Tab 1"
         TabPicture(1)   =   "ArtPflege.frx":0326
         Tab(1).ControlEnabled=   0   'False
         Tab(1).ControlCount=   0
         TabCaption(2)   =   "Tab 2"
         TabPicture(2)   =   "ArtPflege.frx":0342
         Tab(2).ControlEnabled=   0   'False
         Tab(2).ControlCount=   0
      End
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
         SelectionMode   =   1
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
         Left            =   2280
         TabIndex        =   19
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
      Begin VB.Image imgAction 
         Height          =   375
         Left            =   240
         Top             =   120
         Width           =   1335
      End
      Begin VB.Label lblAuswahlWert 
         Alignment       =   1  'Rechts
         BorderStyle     =   1  'Fest Einfach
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
         TabIndex        =   17
         Top             =   0
         Width           =   615
      End
      Begin VB.Label lblAuswahl 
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
         TabIndex        =   16
         Top             =   0
         Width           =   615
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
         TabIndex        =   5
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
         TabIndex        =   7
         Top             =   270
         Width           =   9615
      End
   End
   Begin MSComDlg.CommonDialog dlg 
      Left            =   960
      Top             =   120
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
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
         NumListImages   =   30
         BeginProperty ListImage1 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "ArtPflege.frx":035E
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "ArtPflege.frx":05F0
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "ArtPflege.frx":090A
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "ArtPflege.frx":0C24
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "ArtPflege.frx":0EB6
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "ArtPflege.frx":1148
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "ArtPflege.frx":1462
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "ArtPflege.frx":16F4
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "ArtPflege.frx":1A0E
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "ArtPflege.frx":1CA0
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "ArtPflege.frx":1F32
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "ArtPflege.frx":224C
            Key             =   ""
         EndProperty
         BeginProperty ListImage13 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "ArtPflege.frx":2566
            Key             =   ""
         EndProperty
         BeginProperty ListImage14 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "ArtPflege.frx":27F8
            Key             =   ""
         EndProperty
         BeginProperty ListImage15 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "ArtPflege.frx":2B12
            Key             =   ""
         EndProperty
         BeginProperty ListImage16 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "ArtPflege.frx":2E2C
            Key             =   ""
         EndProperty
         BeginProperty ListImage17 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "ArtPflege.frx":3146
            Key             =   ""
         EndProperty
         BeginProperty ListImage18 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "ArtPflege.frx":3460
            Key             =   ""
         EndProperty
         BeginProperty ListImage19 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "ArtPflege.frx":36F2
            Key             =   ""
         EndProperty
         BeginProperty ListImage20 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "ArtPflege.frx":3984
            Key             =   ""
         EndProperty
         BeginProperty ListImage21 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "ArtPflege.frx":3C16
            Key             =   ""
         EndProperty
         BeginProperty ListImage22 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "ArtPflege.frx":3F30
            Key             =   ""
         EndProperty
         BeginProperty ListImage23 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "ArtPflege.frx":424A
            Key             =   ""
         EndProperty
         BeginProperty ListImage24 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "ArtPflege.frx":4564
            Key             =   ""
         EndProperty
         BeginProperty ListImage25 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "ArtPflege.frx":487E
            Key             =   ""
         EndProperty
         BeginProperty ListImage26 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "ArtPflege.frx":4B98
            Key             =   ""
         EndProperty
         BeginProperty ListImage27 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "ArtPflege.frx":4E2A
            Key             =   ""
         EndProperty
         BeginProperty ListImage28 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "ArtPflege.frx":50BC
            Key             =   ""
         EndProperty
         BeginProperty ListImage29 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "ArtPflege.frx":534E
            Key             =   ""
         EndProperty
         BeginProperty ListImage30 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "ArtPflege.frx":5668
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
         NumListImages   =   30
         BeginProperty ListImage1 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "ArtPflege.frx":5982
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "ArtPflege.frx":5A94
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "ArtPflege.frx":5DAE
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "ArtPflege.frx":5F88
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "ArtPflege.frx":609A
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "ArtPflege.frx":632C
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "ArtPflege.frx":65BE
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "ArtPflege.frx":6850
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "ArtPflege.frx":6B6A
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "ArtPflege.frx":6DFC
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "ArtPflege.frx":708E
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "ArtPflege.frx":73A8
            Key             =   ""
         EndProperty
         BeginProperty ListImage13 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "ArtPflege.frx":76C2
            Key             =   ""
         EndProperty
         BeginProperty ListImage14 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "ArtPflege.frx":7954
            Key             =   ""
         EndProperty
         BeginProperty ListImage15 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "ArtPflege.frx":7C6E
            Key             =   ""
         EndProperty
         BeginProperty ListImage16 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "ArtPflege.frx":7F88
            Key             =   ""
         EndProperty
         BeginProperty ListImage17 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "ArtPflege.frx":82A2
            Key             =   ""
         EndProperty
         BeginProperty ListImage18 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "ArtPflege.frx":85BC
            Key             =   ""
         EndProperty
         BeginProperty ListImage19 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "ArtPflege.frx":86CE
            Key             =   ""
         EndProperty
         BeginProperty ListImage20 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "ArtPflege.frx":87E0
            Key             =   ""
         EndProperty
         BeginProperty ListImage21 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "ArtPflege.frx":88F2
            Key             =   ""
         EndProperty
         BeginProperty ListImage22 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "ArtPflege.frx":8C0C
            Key             =   ""
         EndProperty
         BeginProperty ListImage23 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "ArtPflege.frx":8F26
            Key             =   ""
         EndProperty
         BeginProperty ListImage24 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "ArtPflege.frx":9240
            Key             =   ""
         EndProperty
         BeginProperty ListImage25 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "ArtPflege.frx":955A
            Key             =   ""
         EndProperty
         BeginProperty ListImage26 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "ArtPflege.frx":9734
            Key             =   ""
         EndProperty
         BeginProperty ListImage27 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "ArtPflege.frx":11C8E
            Key             =   ""
         EndProperty
         BeginProperty ListImage28 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "ArtPflege.frx":190E4
            Key             =   ""
         EndProperty
         BeginProperty ListImage29 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "ArtPflege.frx":193FE
            Key             =   ""
         EndProperty
         BeginProperty ListImage30 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "ArtPflege.frx":19718
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin VB.Menu mnuDatei 
      Caption         =   "&Datei"
      Begin VB.Menu mnuDateiInd 
         Caption         =   "Datenpflege &ARTIKEL"
         Index           =   0
      End
      Begin VB.Menu mnuDateiInd 
         Caption         =   "Datenpflege &KUNDEN"
         Index           =   1
      End
      Begin VB.Menu mnuDateiInd 
         Caption         =   "&Poolpflege"
         Index           =   2
      End
      Begin VB.Menu mnuDummy1 
         Caption         =   "-"
      End
      Begin VB.Menu mnuBeenden 
         Caption         =   "&Beenden"
      End
   End
   Begin VB.Menu mnuBearbeiten 
      Caption         =   "&Bearbeiten"
      Begin VB.Menu mnuBearbeitenInd 
         Caption         =   "&Neue Liste"
         Index           =   0
         Shortcut        =   {F2}
      End
      Begin VB.Menu mnuBearbeitenInd 
         Caption         =   ""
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
         Caption         =   "&Alle Zeilen auswählen"
         Index           =   10
         Shortcut        =   +{F3}
      End
      Begin VB.Menu mnuBearbeitenInd 
         Caption         =   "Auswahl &rücksetzen"
         Index           =   11
         Shortcut        =   +{F4}
      End
      Begin VB.Menu mnuBearbeitenInd 
         Caption         =   "S&tatistik"
         Index           =   12
         Shortcut        =   +{F5}
      End
      Begin VB.Menu mnuBearbeitenInd 
         Caption         =   "Auswahl &verarbeiten"
         Index           =   13
         Shortcut        =   +{F6}
      End
      Begin VB.Menu mnuBearbeitenInd 
         Caption         =   "Löschen alter &Bezüge"
         Index           =   14
         Shortcut        =   +{F7}
      End
      Begin VB.Menu mnuBearbeitenInd 
         Caption         =   "&Suchen"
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
      Begin VB.Menu mnuDummy8 
         Caption         =   "-"
      End
      Begin VB.Menu mnuFont 
         Caption         =   "Schriftart und -größe ..."
         Index           =   0
      End
      Begin VB.Menu mnuDummy10 
         Caption         =   "-"
      End
      Begin VB.Menu mnuZusatzInfo 
         Caption         =   "Artikel-S&tatistik"
      End
      Begin VB.Menu mnuDummy9 
         Caption         =   "-"
      End
      Begin VB.Menu mnuInfoBereich 
         Caption         =   "&Infobereich"
      End
      Begin VB.Menu mnuSummen 
         Caption         =   "Summen&zeilen"
      End
   End
End
Attribute VB_Name = "frmArtPflege"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Const INI_SECTION = "ArtikelPflege"
Const INFO_SECTION = "Infobereich ArtikelPflege"

Dim WithEvents opToolbar As clsToolbar
Attribute opToolbar.VB_VarHelpID = -1
Dim opBereich As clsOpBereiche
Dim InfoMain As clsInfoBereich

'Dim InRowColChange%
Dim HochfahrenAktiv%
Dim ProgrammModus%
    
Dim SortCol%
Dim SortModus%

Dim SortCols%(5)
Dim AnzSortCols%

Dim iArbeitAnzZeilen%

Dim LöschenBisDat As Date

Dim JahresGrenzen%(1, 2)
Dim SumUmsatz#(1), SumErtrag#(1), ArtUmsatz#(1, 4), ArtErtrag#(1, 4)
Dim Dat010407%

Private Type VIPklasse
    Umsatz As Long
    Spanne As Integer
End Type
Dim VIPklassen(4) As VIPklasse
Dim VIPumsatz%, VIPspanne%
Dim VIPanzahl&(5)

Private Type MonatsErtrag
    Ertrag As Double
    AnzBesuche As Integer
    AnzBarBesuche As Integer
End Type
Dim MonatsErträge(180) As MonatsErtrag

Private Const DefErrModul = "ARTPFLEGE.FRM"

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

ProgrammTyp% = index

Call InitProgrammTyp

HochfahrenAktiv% = False
Call Form_Resize

If (ProgrammTyp% = 2) Then
    Call PoolPflegeListe
ElseIf (AufrufsListe$ = "") Then
    cmdToolbar(MENU_F2 + 1).Value = True
End If

Call DefErrPop
End Sub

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

Select Case NeuerModus%
    Case 0
        mnuDatei.Enabled = True
        mnuBearbeiten.Enabled = True
        mnuAnsicht.Enabled = True
        
        On Error Resume Next
        For i% = MENU_F2 To MENU_SF9
            mnuBearbeitenInd(i%).Enabled = EnabledArray%(i%)
        Next i%
        On Error GoTo DefErr
        
        mnuBearbeitenLayout.Checked = False
        
        cmdOk(0).Default = True
        cmdEsc(0).Cancel = True

        flxarbeit(0).BackColorSel = vbHighlight
        flxInfo(0).BackColorSel = vbHighlight
        
        h$ = Me.Caption
        ind% = InStr(h$, " (EDITIER-MODUS)")
        If (ind% > 0) Then h$ = Left$(h$, ind% - 1)
        Me.Caption = h$
    Case 1
        mnuDatei.Enabled = False
        mnuBearbeiten.Enabled = True
        mnuAnsicht.Enabled = False
        
        For i% = MENU_F2 To MENU_SF9
            EnabledArray%(i%) = mnuBearbeitenInd(i%).Enabled
        Next i%
        
        mnuBearbeitenInd(MENU_F2).Enabled = True
        mnuBearbeitenInd(MENU_F3).Enabled = False
        mnuBearbeitenInd(MENU_F4).Enabled = False
        mnuBearbeitenInd(MENU_F5).Enabled = True
        mnuBearbeitenInd(MENU_F6).Enabled = False
        mnuBearbeitenInd(MENU_F7).Enabled = False
        mnuBearbeitenInd(MENU_F8).Enabled = True
        mnuBearbeitenInd(MENU_F9).Enabled = False
        mnuBearbeitenInd(MENU_SF2).Enabled = False
        mnuBearbeitenInd(MENU_SF3).Enabled = False
        mnuBearbeitenInd(MENU_SF4).Enabled = False
        mnuBearbeitenInd(MENU_SF5).Enabled = False
        mnuBearbeitenInd(MENU_SF6).Enabled = False
        mnuBearbeitenInd(MENU_SF7).Enabled = False
        mnuBearbeitenInd(MENU_SF8).Enabled = False
        
        mnuBearbeitenLayout.Checked = True
        
        cmdOk(0).Default = True
        cmdEsc(0).Cancel = True

        flxarbeit(0).BackColorSel = vbMagenta
        flxInfo(0).BackColorSel = vbMagenta
        
        h$ = Me.Caption
        Me.Caption = h$ + " (EDITIER-MODUS)"
End Select

For i% = 0 To 7
    cmdToolbar(i% + 1).Enabled = mnuBearbeitenInd(i%).Enabled
Next i%
For i% = 8 To 15
    cmdToolbar(i% + 1).Enabled = mnuBearbeitenInd(i% + 1).Enabled
Next i%

'Me.Caption = ProgrammName$ + lblArbeit(NeuerModus%).Caption
        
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

'Unload Me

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

Private Sub flxarbeit_DragDrop(index As Integer, Source As Control, x As Single, Y As Single)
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
Call opToolbar.Move(flxarbeit(index), picBack(index), Source, x, Y)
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

Private Sub flxArbeit_MouseUp(index As Integer, Button As Integer, Shift As Integer, x As Single, Y As Single)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("flxArbeit_MouseUp")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
Select Case DefErrAnswer(Err.Source, Err.Number, Err.Description, DefErrModul)
Case vbRetry
  Resume
Case vbIgnore
  Resume Next
End Select
End
DefErrEnd:
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Dim i%, col%, row%, iSortModus%, OrgSortCol%, SortNeu%
Dim KeyCol%
Dim dKey#
Dim h$, key$
Dim iDat As Date

OrgSortCol% = SortCol%
SortNeu% = True
With flxarbeit(0)
    KeyCol% = .Cols - 2
    
    row% = .row
    
    If (.Rows <= 2) Then
        Call DefErrPop: Exit Sub
    End If
    
    If (Y <= .RowHeight(0) + 45) Then
        col% = .Cols - 1
        For i% = 1 To (.Cols - 1)
            If (x < .ColPos(i%) + 45) Then
                col% = i% - 1
                Exit For
            End If
        Next i%
        
        SortCol% = col%
        
        .Redraw = False
        
        If ((Shift And 2) = 0) Then
            .FillStyle = flexFillRepeat
            .row = 1
            .col = KeyCol%
            .RowSel = .Rows - 1
            .ColSel = .col
            .Text = ""
        
            .row = 0
            .col = 0
            .RowSel = .row
            .ColSel = .Cols - 1
'            .CellFontBold = False
            .CellBackColor = .BackColor
            .FillStyle = flexFillSingle
        
            If (SortCol% <> OrgSortCol%) Then
                SortModus% = 0
            Else
                SortModus% = (SortModus% + 1) Mod 2
            End If
            
            AnzSortCols% = 1
            SortCols%(0) = SortCol%
        ElseIf (SortCol% = OrgSortCol%) Then
            SortModus% = (SortModus% + 1) Mod 2
            SortNeu% = 0
        Else
            SortCols%(AnzSortCols%) = SortCol%
            AnzSortCols% = AnzSortCols% + 1
        End If
        
        If (SortNeu%) Then
            For i% = 1 To (.Rows - 1)
                iSortModus% = ActProgram.SortTyp(col% + 1)
'                If (iSortModus% = 3) Then
'                   h$ = .TextMatrix(i%, col% - 1)
'                Else
                    h$ = .TextMatrix(i%, col%)
'                End If
                
                Select Case iSortModus%
                
                    Case 0
                        key$ = h$
                    Case 1
'                        dKey# = xVal(h$)
'                        If (dKey# >= 0) Then
'                            key$ = Format(dKey#, "+000000.00")
'                        Else
'                            key$ = Format(dKey#, "000000.00")
'                        End If
                        dKey# = xVal(h$) + 1000000
'                        If (dKey# >= 0) Then
'                            key$ = Format(dKey#, "+000000.00")
'                        Else
                            key$ = Format(dKey#, "0000000.00")
'                        End If
                    Case 2
                        If (h$ = "") Then
                            iDat = "01.01.1900"
                        Else
                            iDat = Left$(h$, 2) + "." + Mid$(h$, 3, 2) + "." + "20" + Right$(h$, 2)
                        End If
                        key$ = Format(iDat, "YYYYMMDD")
                    Case 3
                        If (h$ = Chr$(214)) Then
                            key$ = "0"
                        Else
                            key$ = "1"
                        End If
                    
                End Select
                
                .TextMatrix(i%, KeyCol%) = .TextMatrix(i%, KeyCol%) + key$
            Next i%
        End If
        
        .row = 1
        .col = KeyCol%
        .RowSel = .Rows - 1
        .ColSel = .col
        .Sort = 5 + SortModus%
        .TopRow = 1
        .row = 1
        .col = 0
        .ColSel = .Cols - 1
        
        .FillStyle = flexFillRepeat
'        .row = 0
'        .col = 0
'        .RowSel = .row
'        .ColSel = .Cols - 1
'        .CellFontBold = False
        .row = 0
        .col = SortCol%
        .RowSel = .row
        .ColSel = .col
'        .CellFontBold = True
'        .CellBackColor = RGB(255, 170, 120) ' vbMagenta
        .FillStyle = flexFillSingle
        
        .row = row%
        .col = 0
        .ColSel = .Cols - 1
        
        .Redraw = True
    End If
End With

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

Private Sub flxInfo_DragDrop(index As Integer, Source As Control, x As Single, Y As Single)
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
Call opToolbar.Move(flxInfo(index), picBack(index), Source, x, Y)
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

Call FormKurzInfo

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

Set frmAction = Me

HochfahrenAktiv% = True

Me.WindowState = vbMaximized

Set opToolbar = New clsToolbar

lblAuswahl(0).Caption = ""

Call wpara.InitFont(Me)
Call HoleIniWerte

Set InfoMain = New clsInfoBereich
Set opBereich = New clsOpBereiche

ProgrammModus% = 0

Font.Name = wpara.FontName(0)
Font.Size = wpara.FontSize(0)


'Call WechselModus(1)
'Call WechselModus(0)

Call InitDateiButtons

'SysManagOk% = 0
If (SysManagOk% = 0) Then
    For i% = 0 To 1
        mnuDateiInd(i%).Enabled = False
        cmdDatei(i%).Enabled = False
    Next i%
    ProgrammTyp% = 2
    AufrufsListe = "P"
End If

Call InitAnimation
Call InitProgrammTyp

HochfahrenAktiv% = False
picBack(0).Visible = True

Call DefErrPop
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

For i% = 1 To 2
    Load cmdDatei(i%)
Next i%

For i% = 0 To 2
    With cmdDatei(i%)
        .Top = 0
        .Left = i% * 900
        .Visible = True
        .ZOrder 1
'        .Caption = "&" + Left$(ProgrammNamen$(i%), 1)
    End With
Next i%
cmdDatei(0).Caption = "&A"
cmdDatei(1).Caption = "&K"
cmdDatei(2).Caption = "&P"

Call DefErrPop
End Sub

Sub InitProgrammTyp()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("InitProgrammTyp")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
Select Case DefErrAnswer(Err.Source, Err.Number, Err.Description, DefErrModul)
Case vbRetry
  Resume
Case vbIgnore
  Resume Next
End Select
End
DefErrEnd:
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Dim i%, h$

HochfahrenAktiv% = True

With picSave
    .Left = 0
    .Top = 0
    .Width = ScaleWidth
    .Height = ScaleHeight
    .ZOrder 0
    .Visible = True
End With

On Error Resume Next
For i% = 1 To 5
    Unload mnuBearbeitenZusatzInd(i%)
Next i%
On Error GoTo DefErr

PoolAktiv = 0
imgAction.Picture = imgToolbar(0).ListImages(26).Picture
'If (ProgrammTyp% = 0) Then
'    Set ActProgram = New clsArtikelPflege
If (ProgrammTyp% = 1) Then
    Set ActProgram = New clsKundenPflege
Else
    If (ProgrammTyp = 2) Then
        imgAction.Picture = imgToolbar(0).ListImages(30).Picture
        PoolAktiv = True
    End If
    Set ActProgram = New clsArtikelPflege
End If

Call ActProgram.Init(Me, opToolbar, InfoMain, opBereich)

h$ = ActProgram.Kennung
Caption = h$
'ProgrammChar$ = Left$(h$, 1)

''''''''''''''''
picBack(0).Visible = True

Call DefErrPop
End Sub

Private Sub lblarbeit_DragDrop(index As Integer, Source As Control, x As Single, Y As Single)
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
Call opToolbar.Move(lblArbeit(index), picBack(index), Source, x, Y)
Call DefErrPop
End Sub

Private Sub lblAuswahl_Click(index As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("lblAuswahl_Click")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
Select Case DefErrAnswer(Err.Source, Err.Number, Err.Description, DefErrModul)
Case vbRetry
  Resume
Case vbIgnore
  Resume Next
End Select
End
DefErrEnd:
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!

cmdToolbar(MENU_F2 + 1).Value = True

Call DefErrPop
End Sub

Private Sub lblInfo_DragDrop(index As Integer, Source As Control, x As Single, Y As Single)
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
Call opToolbar.Move(lblInfo(index), picBack(index), Source, x, Y)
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

With flxarbeit(0)
    pzn$ = .TextMatrix(.row, 2)
    txt$ = Trim(.TextMatrix(.row, 3)) + "  " + Trim(.TextMatrix(.row, 4)) + .TextMatrix(.row, 5)
End With

Select Case index

    Case MENU_F2
        If (ProgrammModus% = 1) Then
            If (ActiveControl.Name = flxInfo(0).Name) Then
                Call InfoMain.InsertInfoBelegung(flxInfo(0).row)
                opBereich.InfoAnzZeilen = InfoMain.AnzInfoZeilen
                Call opBereich.RefreshBereich
                Call FormKurzInfo
            End If
        Else
            If (ProgrammTyp = 2) Then
                ProgrammTyp = 0
'                With flxarbeit(0)
'                    .ColWidth(0) = TextWidth(String(2, "X"))
'                    .ColWidth(3) = .ColWidth(3) - (.ColWidth(0) + .ColWidth(1))
'                End With
            End If
            frmArtPflegePara.Show 1
            tabF3.Tab = 0
            flxarbeit(0).SetFocus
        End If
    
    Case MENU_F3
        With tabF3
            .Tab = (.Tab + 1) Mod .Tabs
        End With
    
    Case MENU_F5
        If (ProgrammModus% = 1) Then
            If (ActiveControl.Name = flxInfo(0).Name) Then
                Call InfoMain.LoescheInfoBelegung(flxInfo(0).row, (flxInfo(0).col - 1) \ 2)
                opBereich.InfoAnzZeilen = InfoMain.AnzInfoZeilen
                Call opBereich.RefreshBereich
                Call FormKurzInfo
            End If
        Else
            Call ToggleAuswahlZeile
            Call NaechsteAuswahlZeile
        End If
        
    Case MENU_F6
        Call DruckeArtikelListe
    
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
            If (ProgrammTyp% = 1) Then
                Call ZusatzFenster(ZUSATZ_KUNDEN, pzn$, txt$)
            Else
                Call ZusatzFenster(ZUSATZ_ARTIKEL, pzn$, txt$)
            End If
        End If
    
    Case MENU_SF2
        Call AnzeigeFenster(TEXT_BESTELLSTATUS, pzn$, txt$)
    
    Case MENU_SF3
        Call AuswahlSetzen
        
    Case MENU_SF4
        Call AuswahlSetzen(False)
    
    Case MENU_SF5
        If (ProgrammTyp% = 1) Then
            FortschrittModus% = 2
            frmFortschritt3.Show 1
            If (AufrufsListe$ <> "") Then
                Unload Me
            End If
        Else
            Call ZeigeStatistik(pzn$)
        End If
        
    Case MENU_SF6
        If (ProgrammTyp% = 2) Then
            Call LöschePoolArtikel
        ElseIf (PoolAktiv) Then
            Call PoolArtikelListe
        Else
            Call AbschlussArtikelListe
        End If
    
    Case MENU_SF7
        If (ProgrammTyp% = 1) Then
            Call LöscheKundenBezüge
        End If
    
    Case MENU_SF8
        Call SucheInListe

    Case MENU_SF9
'        txtMatchcode.SetFocus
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

Private Sub mnuFont_Click(index As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("mnuFont_Click")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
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

erg% = wpara.EditFont(dlg, index)
If (erg%) Then
    Call wpara.InitFont(Me)
    Call opBereich.ResizeWindow

'    frmKundStamm.flxarbeit(0).Rows = 1

    'frmAction.flxInfo(0).Clear
'    Call cboMitarbeiter_Click
    'Call ActProgram.mnuFontClick
End If

Call DefErrPop
End Sub

Private Sub mnuInfoBereich_Click()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("mnuInfoBereich_Click")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
Select Case DefErrAnswer(Err.Source, Err.Number, Err.Description, DefErrModul)
Case vbRetry
  Resume
Case vbIgnore
  Resume Next
End Select
End
DefErrEnd:
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!

If (mnuInfoBereich.Checked) Then
    mnuInfoBereich.Checked = False
    opBereich.InfoAnzZeilen = 0
Else
    mnuInfoBereich.Checked = True
    opBereich.InfoAnzZeilen = InfoMain.AnzInfoZeilen
End If
ActProgram.InfoBereichAktiv = mnuInfoBereich.Checked

opBereich.RefreshBereich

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

If (mnuZusatzInfo.Checked) Then
    mnuZusatzInfo.Checked = False
Else
    mnuZusatzInfo.Checked = True
End If
ActProgram.ZusatzInfoAktiv = mnuZusatzInfo.Checked

opBereich.InfoZusatz = ActProgram.ZusatzInfoAktiv

opBereich.RefreshBereich

Call DefErrPop
End Sub

Private Sub mnuSummen_Click()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("mnuSummen_Click")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
Select Case DefErrAnswer(Err.Source, Err.Number, Err.Description, DefErrModul)
Case vbRetry
  Resume
Case vbIgnore
  Resume Next
End Select
End
DefErrEnd:
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!

If (mnuSummen.Checked) Then
    mnuSummen.Checked = False
Else
    mnuSummen.Checked = True
End If
ActProgram.SummenAktiv = mnuSummen.Checked

opBereich.ArbeitWasDarunter = ActProgram.SummenAktiv
flxSummen.Visible = ActProgram.SummenAktiv

opBereich.RefreshBereich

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

Private Sub picBack_DragDrop(index As Integer, Source As Control, x As Single, Y As Single)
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
Call opToolbar.Move(picBack(index), picBack(index), Source, x, Y)
Call DefErrPop
End Sub

Private Sub picBack_MouseMove(index As Integer, Button As Integer, Shift As Integer, x As Single, Y As Single)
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
If (picToolTip.Visible = True) Then
    picToolTip.Visible = False
End If

Call DefErrPop
End Sub

Private Sub picToolbar_MouseDown(Button As Integer, Shift As Integer, x As Single, Y As Single)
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
picToolbar.Drag (vbBeginDrag)
opToolbar.DragX = x
opToolbar.DragY = Y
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
    If (ActiveControl.Name = flxInfo(0).Name) Then
        With flxInfo(0)
            row% = .row
            col% = .col
            h$ = RTrim(.Text)
        End With
        If (col% Mod 2) Then
            If (ProgrammTyp% = 0) Then
                Call InfoMain.EditInfoBelegung
            Else
                Call InfoMain.EditInfoBelegung(3)
            End If
            Call FormKurzInfo
        End If
    End If
ElseIf (ActiveControl.Name = flxarbeit(0).Name) Then
    Call ToggleAuswahlZeile
ElseIf (ActiveControl.Name = flxInfo(0).Name) Then
    With flxInfo(0)
        row% = .row
        col% = .col
        h$ = RTrim(.Text)
    End With
    If (col% = 0) Then
'        Call ActProgram.cmdOkClick(h$)
    End If
End If

Call DefErrPop
End Sub

Public Sub FormKurzInfo()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("FormKurzInfo")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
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
pzn$ = RTrim$(flxarbeit(0).TextMatrix(row%, 2))
If (pzn$ = "XXXXXXX") Then Call DefErrPop: Exit Sub
If (pzn$ = "") Then Call DefErrPop: Exit Sub
If (ProgrammTyp% = 0) And (Len(pzn$) <> 8) Then Call DefErrPop: Exit Sub

row% = flxarbeit(0).row
iRow% = flxInfo(0).row
iCol% = flxInfo(0).col

Call ActProgram.ZeigeInfoBereich(pzn$)

flxInfo(0).row = iRow%
flxInfo(0).col = iCol%

If (opBereich.InfoZusatz) Then
    Call ZeigeInfoZusatz(pzn$)
End If

Call DefErrPop
End Sub

Sub ZeigeInfoZusatz(pzn$)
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
Dim i%, j%, monat%, erg%
Dim jahr&, AltJahr&, Termin&
Dim iWert!
Dim ArtStat1 As clsArtStatistik


With flxInfoZusatz(0)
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

    Set ArtStat1 = New clsArtStatistik
    erg% = ArtStat1.StatistikRechnen(pzn$)
    If (erg%) Then
        AltJahr& = -1
        j% = 0
        For i% = 0 To 12
            Termin& = ArtStat1.Anfang - i% - 1
            jahr& = (Termin& - 1) \ 12
            monat% = Termin& - jahr& * 12
            If (AltJahr& <> jahr&) Then
                .TextMatrix(0, j%) = Str$(jahr&)
                iWert! = ArtStat1.JahresWert(jahr&)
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
                AltJahr& = jahr&
            End If

            .TextMatrix(0, j%) = para.MonatKurz(monat%)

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
    Set ArtStat1 = Nothing
    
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

'erg% = SuchArtikel%(UCase(SearchLetter$), opBereich.ArbeitAnzZeilen)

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

Private Sub tabF3_Click(PreviousTab As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("tabF3_Click")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
Select Case DefErrAnswer(Err.Source, Err.Number, Err.Description, DefErrModul)
Case vbRetry
  Resume
Case vbIgnore
  Resume Next
End Select
End
DefErrEnd:
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!

Call ActProgram.TabF3Click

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
Dim dFont#
Dim sp&
Dim FormStr$, h$
            
h$ = "ABCDEFGHIJKLMNOPQRSTUVWXYZ"
h$ = h$ + h$ + h$ + h$ + h$

With flxarbeit(0)
'    For i% = 20 To 5 Step -1
'        Font.Size = i%
''        If (TextWidth(String(145, "X")) > .Width) Then
'        If (TextWidth(h$) < .Width) Then
'            Exit For
'        End If
'    Next i%
    .Font.Size = Font.Size

    Call ActProgram.RefreshFlxArbeitSpalten
End With
    
With imgAction
    .Left = flxInfo(0).Left
    .Top = flxInfo(0).Top
    .Width = flxInfo(0).Height
    .Height = flxInfo(0).Height
    .Stretch = True
End With
        
With flxInfo(0)
    .Width = .Width - .Height - 90
    .Left = .Left + .Height + 90
    
    sp& = .Width / 6
    .ColWidth(0) = 0
    For i% = 1 To 6
        .ColWidth(i%) = sp&
    Next i%
End With

With flxInfoZusatz(0)
    .Cols = 15
    sp& = .Width / 15
    For i% = 0 To 14
        .ColWidth(i%) = sp&
    Next i%
End With
        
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
Dim i%, spBreite%, diff%, RowHe%, wi%

With lblAuswahl(0)
    .FontSize = Me.FontSize + 2
    .Width = Me.ScaleWidth / 3
    .Height = Me.TextHeight(.Caption) * 2
    .Alignment = 2
    .BorderStyle = 1

    .Left = flxarbeit(0).Left + (flxarbeit(0).Width - .Width) / 2
    .Top = wpara.LinksX
End With

With lblAuswahlWert(0)
    .Left = lblAuswahl(0).Left + lblAuswahl(0).Width + 300
    .Top = wpara.TitelY
    .Width = flxarbeit(0).Left + flxarbeit(0).Width - .Left
    .Height = 2 * TextHeight("Äg")
    .Visible = False
End With

With tabF3
    .Top = lblAuswahlWert(0).Top + lblAuswahlWert(0).Height + 150
    .Left = wpara.LinksX
    .Width = flxarbeit(0).Width
    .Height = .TabHeight + 150
    .Font.Size = wpara.FontSize(0) + 2
End With

With flxarbeit(0)
'    diff% = (lblAuswahlWert(0).Top + lblAuswahlWert(0).Height + 90) - .Top
    diff% = (tabF3.Top + tabF3.Height) - .Top
    .Top = .Top + diff% - 30
    
    .Height = .Height - diff% - .RowHeight(0)
    
    RowHe% = .RowHeight(1)
    iArbeitAnzZeilen% = (.Height - 90) \ RowHe%
    .Height = RowHe% * iArbeitAnzZeilen% + .RowHeight(0) + 90
End With

On Error Resume Next
With flxSummen
    .Visible = ActProgram.SummenAktiv
    
    .Top = flxarbeit(0).Top + flxarbeit(0).Height
    .Left = flxarbeit(0).Left
'    If (ProgrammTyp% = 0) Then
'        .Height = (opBereich.ZeilenHoeheY * 2) + 90
'    Else
'        .Height = opBereich.ZeilenHoeheY + 90
'    End If
    If (ProgrammTyp% = 1) Then
        .Height = opBereich.ZeilenHoeheY + 90
    Else
        .Height = (opBereich.ZeilenHoeheY * 2) + 90
    End If
    .Width = flxarbeit(0).Width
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

For i% = 0 To 0
    lblAuswahl(i%).BackColor = wpara.FarbeArbeit
    lblAuswahlWert(i%).BackColor = wpara.FarbeArbeit
Next i%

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
    .Text = h2$
    .BackColor = vbWhite
    .Visible = True
End With

frmEdit.Show 1
           
If (EditErg%) Then
    If (Trim$(EditTxt$) <> "") Then
        InfoMain.Bezeichnung(EditRow%, (EditCol% - 1) \ 2) = EditTxt$
        Call FormKurzInfo
    End If
End If

Call DefErrPop
End Sub

Sub ToolbarUpdateFlag(tbStatus%)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("ToolbarUpdateFlag")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
Select Case DefErrAnswer(Err.Source, Err.Number, Err.Description, DefErrModul)
Case vbRetry
  Resume
Case vbIgnore
  Resume Next
End Select
End
DefErrEnd:
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call opToolbar.UpdateFlag(tbStatus%)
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
        Call ToggleAuswahlZeile
        Call NaechsteAuswahlZeile
    ElseIf (InStr("ABCDEFGHIJKLMNOPQRSTUVWXYZ", UCase(Chr$(KeyAscii))) > 0) Then
        Call SelectZeile(UCase(Chr$(KeyAscii)))
    End If
End If

Call DefErrPop
End Sub

Sub NaechsteAuswahlZeile()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("NaechsteAuswahlZeile")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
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
'        If (.TopRow + opBereich.ArbeitAnzZeilen - 1 <= .row) Then
        If (.TopRow + iArbeitAnzZeilen - 1 <= .row) Then
            .TopRow = .row
        End If
    End If
    .col = 0
    .ColSel = .Cols - 1
End With

'Call AuswahlRowChange(vbKeyDown)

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
Dim RkLaufNr&
Dim h$, KalkText$, DirektWerte$
Static aFlexRow%

ZeilenWechsel% = False

With flxarbeit(0)
    If (NurNormalMachen%) Then
'        .HighLight = flexHighlightNever
        KeinRowColChange% = True

        aRow% = .row
        aCol% = .col

        If (aFlexRow% < .Rows) Then
            .FillStyle = flexFillRepeat
            .row = aFlexRow%
            .col = 0
            .ColSel = .Cols - 1
            .CellForeColor = .ForeColor
            .FillStyle = flexFillSingle
            .col = aCol%
        End If

        aFlexRow% = .row
        KeinRowColChange% = False
    ElseIf (aFlexRow% <> .row) Then
        .HighLight = flexHighlightNever
        KeinRowColChange% = True

        aRow% = .row
        aCol% = .col

        .FillStyle = flexFillRepeat

        If (aFlexRow% < .Rows) Then
            .row = aFlexRow%
            .col = 0
            .ColSel = .Cols - 1
            .CellForeColor = .ForeColor
            .row = aRow%
        End If

        .col = 0
        .ColSel = .Cols - 1

        .CellForeColor = wpara.FarbeAktZeile

        .FillStyle = flexFillSingle
        .col = aCol%

        Call FormKurzInfo

        aFlexRow% = .row

        .HighLight = flexHighlightWithFocus
        KeinRowColChange% = False

        ZeilenWechsel% = True
    End If
            
'    .col = 0
'    .ColSel = .Cols - 1
End With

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

'Call GeloeschteWeg

Call ProgrammEnde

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

'Private Sub tmrStart_Timer()
''DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
'Call DefErrFnc("tmrStart_Timer")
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
'tmrStart.Enabled = False
'
'txtMatchcode.text = Chr$(1)
'cmdOk(0).Value = True
'
''Call HoleMerkzettel
'
'Call DefErrPop
'End Sub

Sub InitForm()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("InitForm")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
Select Case DefErrAnswer(Err.Source, Err.Number, Err.Description, DefErrModul)
Case vbRetry
  Resume
Case vbIgnore
  Resume Next
End Select
End
DefErrEnd:
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Dim i%, ind%, IstPzn%, l%
Dim OrgStammdatenPzn$, ch$

If (Left$(AufrufsListe$, 1) = "P") Then
    MySendKeys "%DP", True
Else
    If (Left$(AufrufsListe$, 1) = "K") Then
        MySendKeys "%DK", True
    End If
    
    AufrufsListe$ = Mid$(AufrufsListe$, 2)
    If (AufrufsListe$ = "V") Then
        cmdToolbar(MENU_SF5).Value = True
    Else
        cmdToolbar(MENU_F2 + 1).Value = True
    End If
End If

Call DefErrPop
End Sub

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
Dim l&

'With Me
'    If (.WindowState = vbMaximized) Then
'        l& = WritePrivateProfileString(INI_SECTION, "StartX", Str$(-9999), INI_DATEI)
'    Else
'        l& = WritePrivateProfileString(INI_SECTION, "StartX", Str$(.Left), INI_DATEI)
'        l& = WritePrivateProfileString(INI_SECTION, "StartY", Str$(.Top), INI_DATEI)
'        l& = WritePrivateProfileString(INI_SECTION, "BreiteX", Str$(.Width), INI_DATEI)
'        l& = WritePrivateProfileString(INI_SECTION, "HoeheY", Str$(.Height), INI_DATEI)
'    End If
'End With

Call opToolbar.SpeicherIniToolbar
Set opToolbar = Nothing
Set InfoMain = Nothing

Call DefErrPop
End Sub

Sub ToggleAuswahlZeile()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("ToggleAuswahlZeile")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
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

KeinRowColChange% = True
With flxarbeit(0)
    h$ = .TextMatrix(.row, 0)
    If (h$ <> "") Then
        h$ = ""
        
'        .col = 1
'        Set .CellPicture = Nothing
    Else
        h$ = Chr$(214)
        
        ' Bild aus ImageList in FlexGrid anzeigen
'        FlexShowPicture imgToolbar(0).ListImages(ImgInd).Picture, .row, 1
    End If
    .TextMatrix(.row, 0) = h$
    
'    If (ProgrammTyp% = 2) Then
'        .FillStyle = flexFillRepeat
'        .col = 0
'        .RowSel = .row
'        .ColSel = .Cols - 1
'        .CellFontItalic = (h$ <> "")
'        .FillStyle = flexFillSingle
'    End If
    
    .col = 0
    .ColSel = .Cols - 1
End With
KeinRowColChange% = False

Call ActProgram.SumArtikelListe

Call DefErrPop
End Sub

'' Bild im FlexGrid in beliebiger Größe anzeigen
'Sub FlexShowPicture(oPicture As Object, ByVal nRow As Long, ByVal nCol As Long, _
'    Optional ByVal nWidth As Long = 16, Optional ByVal nHeight As Long = 16, Optional ByVal nBackColor As Long = vbWhite)
''DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
'Call DefErrFnc("FlexShowPicture")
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
'Dim IconWidth%, IconHeight%
'
'With flxarbeit(0)
'  ' Zeile und Spalte festlegen
'  .row = nRow
'  .col = nCol
'
'  IconWidth% = nWidth * Screen.TwipsPerPixelX
'  IconHeight% = nHeight * Screen.TwipsPerPixelX
'
'  ' Bild in die PictureBox zeichnen
'  With picTemp
'    .BackColor = .BackColor ' nBackColor
'    .Width = flxarbeit(0).ColWidth(1)
'    .Height = flxarbeit(0).RowHeight(flxarbeit(0).row)  ' IconHeight%
'    .AutoRedraw = True
''    .PaintPicture oPicture, (.ScaleWidth - IconWidth) / 2, 0, IconWidth%, .ScaleHeight
'    .PaintPicture oPicture, (.ScaleWidth - IconWidth) / 2, (.ScaleHeight - IconHeight) / 2, IconWidth%, IconHeight%
'    .AutoRedraw = False
'  End With
'
'  .CellAlignment = flexAlignCenterCenter
'
'  ' Bild der Zelle im FlexGrid zuweisen
'  Set .CellPicture = picTemp.Image
'End With
'
'Call DefErrPop
'End Sub

Sub AuswahlSetzen(Optional iHakerl% = True)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("AuswahlSetzen")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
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

If (iHakerl%) Then
    h$ = Chr$(214)
Else
    h$ = ""
End If

With flxarbeit(0)
    .Redraw = False
    
    Call HighlightZeile(True)
    
    For i% = .FixedRows To (.Rows - 1)
        .row = i%
        .TextMatrix(i%, 0) = h$
    
'        If (h$ <> "") Then
'            ' Bild aus ImageList in FlexGrid anzeigen
'            FlexShowPicture imgToolbar(0).ListImages(28).Picture, .row, 1
'        Else
'            .col = 1
'            Set .CellPicture = Nothing
'        End If
    Next i%
    
    .Redraw = True
    .TopRow = .FixedRows
    .row = .FixedRows
    .col = 0
    .ColSel = .Cols - 1
    If (.Visible) Then
        .SetFocus
    End If
    
    Call FormKurzInfo
End With

Call ActProgram.SumArtikelListe

Call DefErrPop
End Sub

Sub DatenPflegeListe()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("DatenPflegeListe")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
Select Case DefErrAnswer(Err.Source, Err.Number, Err.Description, DefErrModul)
Case vbRetry
  Resume
Case vbIgnore
  Resume Next
End Select
End
DefErrEnd:
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Dim i%, j%, drucken%, IntStreichungTyp%, VkLagerTyp%, NurVbm%, NurEigene%, NurKurzLäufer%, NurOhneLief%, NurFest%, NurFestAvp%
Dim AnzVerfall%, heute%, ok%, AnzGef%
Dim AbInt%, AbInt1%, AbInt2%, LlInt%
Dim MaxDS&
Dim AbStr$, AbStr1$, AbStr2$, LlStr$, VerfallAbStr$, VerfallBisStr$
Dim NettoVk#, RohAufschlag#
Dim h$, key$, AltKey$, pzn$, s$, s1$, vbm$, KuLa$, jj$, VerfallDatei$

Dim Prozent!, StartZeit!, Dauer!, GesamtDauer!, RestDauer!

'VerfallDatei$ = "WinPfleg.dat"
'
'On Error Resume Next
'Kill VerfallDatei$
'On Error GoTo DefErr
'
'WINPFLEG_ID% = FileOpen(VerfallDatei$, "RW")

On Error Resume Next
Err.Clear
Set SonderPrDB = OpenDatabase(SONDERPR_DB, False, True)
SonderPrOk% = (Err.Number = 0)
Err.Clear
On Error GoTo DefErr


'MaxArtikelListeSize% = 1000

Call InitPatternTest
MaxDS& = ActProgram.MaxDS

frmFortschritt3!prgBestVors.Max = MaxDS&
StartZeit! = Timer
AnzGef% = 0

lblAuswahl(0).Caption = AktListenName$

With flxarbeit(0)
    .Redraw = False
    .Rows = .FixedRows
End With

For i% = 1 To MaxDS&
    If (ActProgram.CheckDS%((i%))) Then
        AnzGef% = AnzGef% + 1
    End If
    
    If (AnzGef% = MaxArtikelListeSize%) Then
        h$ = "Achtung!" + vbCrLf + vbCrLf + "Maximale Listengrösse von" + Str$(MaxArtikelListeSize%) + " erreicht!"
        h$ = h$ + vbCrLf + vbCrLf + "JA: vollständige Liste einlesen"
        h$ = h$ + vbCrLf + "NEIN: aktuelle Listengrösse beibehalten"
        h$ = h$ + vbCrLf + "(Tip: mit F6-Drucken VOLLSTÄNDIGE Artikel-Liste!)"
        If (MessageBox(h$, vbInformation Or vbYesNo Or vbDefaultButton2) <> vbYes) Then
            Exit For
        End If
    End If
    
    If (i% Mod 100 = 0) Then
        frmFortschritt3!lblBestVorsStatusWert(0).Caption = i%
        frmFortschritt3!lblBestVorsStatusWert(1).Caption = AnzGef%
        Dauer! = Timer - StartZeit!
        frmFortschritt3!lblBestVorsDauerWert(0).Caption = Format$(Dauer! \ 60, "##0") + ":" + Format$(Dauer! Mod 60, "00")
        Prozent! = (i% / MaxDS&) * 100!
        If (Prozent! > 0) Then
            GesamtDauer! = (Dauer! / Prozent!) * 100!
        Else
            GesamtDauer! = Dauer!
        End If
        RestDauer! = GesamtDauer! - Dauer!
        frmFortschritt3!lblBestVorsDauerWert(1).Caption = Format$(RestDauer! \ 60, "##0") + ":" + Format$(RestDauer! Mod 60, "00")
        frmFortschritt3!prgBestVors.Value = i%
        frmFortschritt3!lblBestVorsProzent.Caption = Format$(Prozent!, "##0") + " %"
        
        h$ = Format$(Prozent!, "##0") + " %"
        With frmFortschritt3!picBestVorsProgress
            .Cls
            .CurrentX = (.ScaleWidth - .TextWidth(h$)) \ 2
            .CurrentY = (.ScaleHeight - .TextHeight(h$)) \ 2
            frmFortschritt3!picBestVorsProgress.Print h$
            frmFortschritt3!picBestVorsProgress.Line (0, 0)-((Prozent! * .ScaleWidth) \ 100, .ScaleHeight), vbHighlight, BF
'                Call BitBlt(.hdc, 0, 0, .ScaleWidth, .ScaleHeight, .hdc, 0, 0, &HCC0020)
        End With
        
        DoEvents
        If (FortschrittAbbruch% = True) Then
            Exit For
        End If
    End If
Next i%

'Close #WINPFLEG_ID%

With flxarbeit(0)
    If (.Rows = .FixedRows) Then
        .AddItem vbTab + vbTab + vbTab + "(leere Liste)"
    End If
    .row = .FixedRows
    .col = 3
    .RowSel = .Rows - 1
    .ColSel = 5
    .Sort = 5

    AnzSortCols% = 3
    SortCol% = 3
    SortCols%(0) = 3
    SortCols%(1) = 4
    SortCols%(2) = 5
        
    .FillStyle = flexFillRepeat
    .row = 0
    .col = 0
    .RowSel = .row
    .ColSel = .Cols - 1
'    .CellFontBold = True
    .CellBackColor = .BackColor
        
    .row = 0
    .col = 0
    .RowSel = .Rows - 1
    .ColSel = .col
    .CellFontName = "Symbol"
'    .CellFontBold = True
    .CellBackColor = vbWhite
    .CellAlignment = flexAlignCenterCenter
    
''''''''''''
    .col = 6
    .row = .FixedRows
    .ColSel = .col + 11
    .RowSel = .Rows - 1
    .CellBackColor = RGB(190, 190, 190)

    .col = 18
    .row = .FixedRows
    .ColSel = .col + 2
    .RowSel = .Rows - 1
    .CellBackColor = RGB(190, 190, 190)

    .col = 21
    .row = .FixedRows
    .ColSel = .col + 8
    .RowSel = .Rows - 1
    .CellBackColor = RGB(190, 190, 190)

    .col = 30
    .row = .FixedRows
    .ColSel = .col + 3
    .RowSel = .Rows - 1
    .CellBackColor = RGB(190, 190, 190)
    
    .col = 37
    .row = .FixedRows
    .ColSel = .col + 2
    .RowSel = .Rows - 1
    .CellBackColor = RGB(190, 190, 190)

    .col = 40
    .row = .FixedRows
    .ColSel = .col + 2
    .RowSel = .Rows - 1
    .CellBackColor = wpara.FarbeDunklerBereich

'    .col = 41
'    .row = .FixedRows
'    .ColSel = .col + 2
'    .RowSel = .Rows - 1
'    .CellBackColor = RGB(190, 190, 190)
    
    .FillStyle = flexFillSingle
    
    .row = 0
    .col = SortCol%
    .RowSel = .row
    .ColSel = .col + 2
'    .CellFontBold = True
'    .CellBackColor = RGB(255, 170, 120) ' vbMagenta
        
    .row = .FixedRows
    .col = 0
    .ColSel = .Cols - 1
    
    .Redraw = True
    
'    If (.Visible) Then
'        .SetFocus
'    End If
End With

Call ActProgram.SumArtikelListe

If (SonderPrOk) Then
    SonderPrDB.Close
End If

Call DefErrPop
End Sub

Sub PoolPflegeListe()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("PoolPflegeListe")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
Select Case DefErrAnswer(Err.Source, Err.Number, Err.Description, DefErrModul)
Case vbRetry
  Resume
Case vbIgnore
  Resume Next
End Select
End
DefErrEnd:
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Dim i%, j%, drucken%, IntStreichungTyp%, VkLagerTyp%, NurVbm%, NurEigene%, NurKurzLäufer%, NurOhneLief%, NurFest%, NurFestAvp%
Dim AnzVerfall%, heute%, ok%, AnzGef%
Dim AbInt%, AbInt1%, AbInt2%, LlInt%
Dim MaxDS&
Dim AbStr$, AbStr1$, AbStr2$, LlStr$, VerfallAbStr$, VerfallBisStr$
Dim NettoVk#, RohAufschlag#
Dim h$, key$, AltKey$, pzn$, s$, s1$, vbm$, KuLa$, jj$, VerfallDatei$

Dim Prozent!, StartZeit!, Dauer!, GesamtDauer!, RestDauer!

Me.MousePointer = vbHourglass

On Error Resume Next
Err.Clear
Set SonderPrDB = OpenDatabase(SONDERPR_DB, False, True)
SonderPrOk% = (Err.Number = 0)
Err.Clear
On Error GoTo DefErr


'MaxArtikelListeSize% = 1000

Call InitPatternTest

Set PoolRec = PoolDB.OpenRecordset("ArtPool", dbOpenTable)
PoolRec.index = "Unique"

MaxDS& = MyRecordCount(PoolDB, "ArtPool")

AnzGef% = 0

lblAuswahl(0).Caption = "Aktuelle Poolartikel"

With flxarbeit(0)
    .Redraw = False
    .Rows = .FixedRows
End With

If (MaxDS > 0) Then
    PoolRec.MoveFirst
End If
For i% = 1 To MaxDS&
    If (ActProgram.CheckDS%(i%)) Then
        AnzGef% = AnzGef% + 1
    End If
    
'    If (AnzGef% > MaxArtikelListeSize%) Then
'        h$ = "Achtung!" + vbCrLf + vbCrLf + "Maximale Listengrösse von" + Str$(MaxArtikelListeSize%) + " erreicht! Einlesevorgang wird abgebrochen!"
'        h$ = h$ + vbCrLf + "(Tip: mit F6-Drucken VOLLSTÄNDIGE Artikel-Liste!)"
'        Call MessageBox(h$, vbInformation)
'        Exit For
'    End If
    If (AnzGef% = MaxArtikelListeSize%) Then
        h$ = "Achtung!" + vbCrLf + vbCrLf + "Maximale Listengrösse von" + Str$(MaxArtikelListeSize%) + " erreicht!"
        h$ = h$ + vbCrLf + vbCrLf + "JA: vollständige Liste einlesen"
        h$ = h$ + vbCrLf + "NEIN: aktuelle Listengrösse beibehalten"
        h$ = h$ + vbCrLf + "(Tip: mit F6-Drucken VOLLSTÄNDIGE Artikel-Liste!)"
        If (MessageBox(h$, vbInformation Or vbYesNo Or vbDefaultButton2) <> vbYes) Then
            Exit For
        End If
    End If
    
    
    PoolRec.MoveNext
Next i%

With flxarbeit(0)
    If (.Rows = .FixedRows) Then
        .AddItem vbTab + vbTab + vbTab + "(leere Liste)"
    End If
    .row = .FixedRows
    .col = 3
    .RowSel = .Rows - 1
    .ColSel = 5
    .Sort = 5

    AnzSortCols% = 3
    SortCol% = 3
    SortCols%(0) = 3
    SortCols%(1) = 4
    SortCols%(2) = 5
        
    .FillStyle = flexFillRepeat
    .row = 0
    .col = 0
    .RowSel = .row
    .ColSel = .Cols - 1
'    .CellFontBold = True
    .CellBackColor = .BackColor
        
'    .row = 0
'    .col = 1
'    .RowSel = .Rows - 1
'    .ColSel = .col
'    .CellFontName = "Symbol"
    
    .row = 0
    .col = 0
    .RowSel = .Rows - 1
    .ColSel = .col
    .CellFontName = "Symbol"
'    .CellFontBold = True
    .CellBackColor = vbWhite
    .CellAlignment = flexAlignCenterCenter
    
''''''''''''
    .col = 6
    .row = .FixedRows
    .ColSel = .col + 11
    .RowSel = .Rows - 1
    .CellBackColor = RGB(190, 190, 190)

    .col = 18
    .row = .FixedRows
    .ColSel = .col + 2
    .RowSel = .Rows - 1
    .CellBackColor = RGB(190, 190, 190)

    .col = 21
    .row = .FixedRows
    .ColSel = .col + 8
    .RowSel = .Rows - 1
    .CellBackColor = RGB(190, 190, 190)

    .col = 30
    .row = .FixedRows
    .ColSel = .col + 3
    .RowSel = .Rows - 1
    .CellBackColor = RGB(190, 190, 190)
    
    .col = 37
    .row = .FixedRows
    .ColSel = .col + 2
    .RowSel = .Rows - 1
    .CellBackColor = RGB(190, 190, 190)

    .col = 40
    .row = .FixedRows
    .ColSel = .col + 2
    .RowSel = .Rows - 1
    .CellBackColor = wpara.FarbeDunklerBereich

'    .col = 43
'    .row = .FixedRows
'    .ColSel = .col + 2
'    .RowSel = .Rows - 1
'    .CellBackColor = RGB(190, 190, 190)
    
    .FillStyle = flexFillSingle
    
    .row = 0
    .col = SortCol%
    .RowSel = .row
    .ColSel = .col + 2
'    .CellFontBold = True
'    .CellBackColor = RGB(255, 170, 120) ' vbMagenta
        
    .TopRow = .FixedRows
    .row = .FixedRows
    .col = 0
    .ColSel = .Cols - 1
    
    .Redraw = True
    
    If (.Visible) Then
        On Error Resume Next
        .SetFocus
        On Error GoTo DefErr
    End If
End With

Call ActProgram.SumArtikelListe

If (SonderPrOk) Then
    SonderPrDB.Close
End If

Me.MousePointer = vbNormal

Call DefErrPop
End Sub

'Function CheckListArtZeile%(FlxRow%)
''DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
'Call DefErrFnc("CheckListArtZeile%")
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
'Dim i%, l%, SortNr%, iTab%, iNr%, pos%, iTyp%, ret%, ParaIndex%, KeyTyp%, ind%
'Dim dVon#, dBis#, dWert#
'Dim sWert$, von$, bis$, Pattern$, Key$, h$
'
'ret% = True
'
'With frmListArt.flxListArt
'    Key$ = Trim(.TextMatrix(FlxRow%, 1))
'    von$ = UCase(Trim(.TextMatrix(FlxRow%, 2)))
'    bis$ = UCase(Trim(.TextMatrix(FlxRow%, 3)))
'    Pattern$ = UCase(Trim(.TextMatrix(FlxRow%, 4)))
'End With
'
'ParaIndex% = 0
'With frmListArt.flxSortierung
'    For i% = (.FixedRows) To (.Rows - 1)
'        If (.TextMatrix(i%, 2) = Key$) Then
'            KeyTyp% = Val(.TextMatrix(i%, 0))
'            ParaIndex% = Val(.TextMatrix(i%, 1))
'            Exit For
'        End If
'    Next i%
'End With
'
'If (ParaIndex% > 0) Then
'    sWert$ = ListArtWert$(ParaIndex%)
'
'    If (KeyTyp% = 3) Then
'        dVon# = iDate(von$)
'        dBis# = iDate(bis$)
'        dWert# = xVal(sWert$)
'    ElseIf (KeyTyp% > 0) And (KeyTyp% < 4) Then
'        dVon# = xVal(von$)
'        dBis# = xVal(bis$)
'        dWert# = xVal(sWert$)
'    End If
'
'    If (ret%) Then
'        If (von$ <> "") Then
'            l% = Len(von$)
'            If (KeyTyp% = 0) Or (KeyTyp% = 4) Then
'                If (Left$(sWert$, l%) < von$) Then
'                    ret% = 0
'                End If
'            Else
'                If (dWert# < dVon#) Then
'                    ret% = 0
'                End If
'            End If
'        End If
'    End If
'    If (ret%) Then
'        If (bis$ <> "") Then
'            l% = Len(bis$)
'            If (KeyTyp% = 0) Or (KeyTyp% = 4) Then
'                If (Left$(sWert$, l%) > bis$) Then
'                    ret% = 0
'                End If
'            Else
'                If (dWert# > dBis#) Then
'                    ret% = 0
'                End If
'            End If
'        End If
'    End If
'    If (ret%) Then
'        If (Pattern$ <> "") Then
'            If (KeyTyp% = 1) Or (KeyTyp% = 2) Or (KeyTyp% = 4) Then
'                If (Left$(Pattern$, 1) <> ",") Then
'                    Pattern$ = "," + Pattern$
'                End If
'                If (Right$(Pattern$, 1) <> ",") Then
'                    Pattern$ = Pattern$ + ","
'                End If
''                ret% = (InStr(Pattern$, "," + Trim(sWert$) + ",") > 0)
'
'                ret% = 0
'                Pattern$ = Mid$(Pattern$, 2)
'                sWert$ = Trim(sWert$)
'                Do
'                    ind% = InStr(Pattern, ",")
'                    If (ind% > 0) Then
'                        h$ = Left$(Pattern$, ind% - 1)
'                        Pattern$ = Mid$(Pattern$, ind% + 1)
'                        If (InStr(sWert$, h$) > 0) Then
'                            ret% = True
'                            Exit Do
'                        End If
'                    Else
'                        Exit Do
'                    End If
'                Loop
'            Else
''                If (Trim(sWert$) <> "") Then
''                    Beep
''                End If
'                ret% = PatternTest(Pattern$, sWert$)
'            End If
'        End If
'    End If
'
'End If
'
'CheckListArtZeile% = ret%
'
'Call DefErrPop
'End Function

Function DruckeArtikelListe%(Optional AlleZeilen% = True)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("DruckeArtikelListe%")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
Select Case DefErrAnswer(Err.Source, Err.Number, Err.Description, DefErrModul)
Case vbRetry
  Resume
Case vbIgnore
  Resume Next
End Select
End
DefErrEnd:
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Dim i%, j%, k%, ind%, Erst%, ErstZeile%, ze%, Hochformat%, wi%, Len9%, Anz9er%, Y%, GanzeSeite%
Dim GesBreite&
Dim GesLagerwert#
Dim tx$, h$, h2$, jjmm$, Altjjmm$, sAlign$

frmDrucken.Show 1
If (DruckAuswahlErg% < 0) Then
    Call DefErrPop: Exit Function
End If

'NameZweiZeilig% = 0
'InfoTexte% = 0
If (DruckAuswahlErg% = 0) Then
    GanzeSeite% = (DruckFormat% = 0)
    If (GanzeSeite% = 0) Then
        Hochformat% = (DruckFormat% = 1)
        If (Hochformat%) Then
            Printer.Orientation = vbPRORPortrait
        Else
            Printer.Orientation = vbPRORLandscape
        End If
    End If
Else
    EXPORT_ID% = FileOpen("\user\text\" + DruckAuswahlTxt$, "O")
End If

Call StartAnimation(Me, "Ausdruck wird erstellt ...")

BezugTitel$ = Me.Caption
BezugKopfTxt$ = lblAuswahl(0).Caption + ", " + Mid$(tabF3.TabCaption(tabF3.Tab), 5)

AnzDruckSpalten% = 0
With flxarbeit(0)
'    wi% = .ColWidth(2)  'PZN
'    Len9% = wi% / 7
    For i% = 0 To (.Cols - 2)
        wi% = .ColWidth(i%)
        If (wi% > 0) Then
            Anz9er% = Int(wi% / .ColWidth(2) * 7) + 1
            
            sAlign$ = "L"
            If (.ColAlignment(i%) = flexAlignRightCenter) Then
                sAlign$ = "R"
            ElseIf (.ColAlignment(i%) = flexAlignCenterCenter) Then
                sAlign$ = "Z"
            End If
            
            ReDim Preserve DruckSpalte(AnzDruckSpalten%)

            With DruckSpalte(AnzDruckSpalten%)
                .Titel = flxarbeit(0).TextMatrix(0, i%)
                .TypStr = String$(Anz9er%, "9")
                .Ausrichtung = sAlign$
            End With
            
            AnzDruckSpalten% = AnzDruckSpalten% + 1
        End If
    Next i%
End With

If (ProgrammTyp% = 0) And (ActProgram.AktAnzeige = 4) Then
    For i% = 7 To (AnzDruckSpalten% - 1)
        With DruckSpalte(i%)
            .TypStr = Trim(.TypStr) + "9"
        End With
    Next i%
End If

If (DruckAuswahlErg% > 0) And (Trim(DruckSpalte(0).Titel) = Chr$(214)) Then
    DruckSpalte(0).Titel = "Mark"
End If

Call InitDruckZeile(True)

DruckSeite% = 0
ze% = 0
            
Erst% = True
ErstZeile% = True
Altjjmm$ = ""

With flxarbeit(0)
    For i% = 1 To (.Rows - 1)
        If (AlleZeilen%) Or (Trim(.TextMatrix(i%, 0) <> "")) Then
            If (ErstZeile%) Then
                Call DruckBezugKopf
                ErstZeile% = 0
                ze% = 0
            End If
            
            h$ = ""
            For j% = 0 To (.Cols - 1)
                If (.ColWidth(j%) > 0) Then
                    h2$ = .TextMatrix(i%, j%)
                    If (j% = 1) Then
                        h2$ = .TextMatrix(i%, j% - 1)
                    End If
                    If (ProgrammTyp% = 0) And (ActProgram.AktAnzeige = 2) Then
                        If (j% >= 21) And (j% <= 28) Then
                            If (Trim(h2$) = "") Then
                                h2$ = "-"
                            End If
                        End If
                    End If
                    
                    h$ = h$ + h2$ + vbTab
                End If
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
    
Call DruckeSummenZeilen(AlleZeilen%)

If (ErstZeile% = 0) Then
'    Call DruckBezugSumme
    If (DruckAuswahlErg% = 0) Then
        Call DruckFuss(False)
        Printer.EndDoc
    End If
End If

If (DruckAuswahlErg% > 0) Then
    Call MessageBox("Datei \user\text\" + DruckAuswahlTxt$ + " wurde erzeugt!", vbInformation)
    Close #EXPORT_ID%
End If

DruckeArtikelListe% = Not (ErstZeile%)
                
Call StopAnimation(Me)

Call DefErrPop
End Function

Function aDruckeArtikelListe%(Optional AlleZeilen% = True)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("aDruckeArtikelListe%")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
Select Case DefErrAnswer(Err.Source, Err.Number, Err.Description, DefErrModul)
Case vbRetry
  Resume
Case vbIgnore
  Resume Next
End Select
End
DefErrEnd:
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Dim i%, j%, k%, ind%, Erst%, ErstZeile%, ze%, Hochformat%, wi%, Len9%, Anz9er%, Y%
Dim GesBreite&
Dim GesLagerwert#
Dim tx$, h$, h2$, jjmm$, Altjjmm$, sAlign$

Hochformat% = (MessageBox("Ausdruck im Querformat ?", vbQuestion Or vbYesNo Or vbDefaultButton2) <> vbYes)
If (Hochformat%) Then
    Printer.Orientation = vbPRORPortrait
Else
    Printer.Orientation = vbPRORLandscape
End If

Call StartAnimation(Me, "Ausdruck wird erstellt ...")

BezugTitel$ = Me.Caption
BezugKopfTxt$ = lblAuswahl(0).Caption + ", " + Mid$(tabF3.TabCaption(tabF3.Tab), 5)

AnzDruckSpalten% = 0
With flxarbeit(0)
'    wi% = .ColWidth(2)  'PZN
'    Len9% = wi% / 7
    For i% = 0 To (.Cols - 2)
        wi% = .ColWidth(i%)
        If (wi% > 0) Then
            Anz9er% = Int(wi% / .ColWidth(2) * 7)
            
            sAlign$ = "L"
            If (.ColAlignment(i%) = flexAlignRightCenter) Then
                sAlign$ = "R"
            ElseIf (.ColAlignment(i%) = flexAlignCenterCenter) Then
                sAlign$ = "Z"
            End If
            
            ReDim Preserve DruckSpalte(AnzDruckSpalten%)

            With DruckSpalte(AnzDruckSpalten%)
                .Titel = flxarbeit(0).TextMatrix(0, i%)
                .TypStr = String$(Anz9er%, "9")
                .Ausrichtung = sAlign$
            End With
            
            AnzDruckSpalten% = AnzDruckSpalten% + 1
        End If
    Next i%
End With

If (ProgrammTyp% = 0) And (ActProgram.AktAnzeige = 4) Then
    For i% = 7 To (AnzDruckSpalten% - 1)
        With DruckSpalte(i%)
            .TypStr = Trim(.TypStr) + "9"
        End With
    Next i%
End If

Call InitDruckZeile(True)

DruckSeite% = 0
ze% = 0
            
Erst% = True
ErstZeile% = True
Altjjmm$ = ""

With flxarbeit(0)
    For i% = 1 To (.Rows - 1)
        If (AlleZeilen%) Or (Trim(.TextMatrix(i%, 0) <> "")) Then
            If (ErstZeile%) Then
                Call DruckBezugKopf
                ErstZeile% = 0
                ze% = 0
            End If
            
            h$ = ""
            For j% = 0 To (.Cols - 1)
                If (.ColWidth(j%) > 0) Then
                    h2$ = .TextMatrix(i%, j%)
                    If (j% = 1) Then
                        h2$ = .TextMatrix(i%, j% - 1)
                    End If
                    If (ProgrammTyp% = 0) And (ActProgram.AktAnzeige = 2) Then
                        If (j% >= 21) And (j% <= 28) Then
                            If (Trim(h2$) = "") Then
                                h2$ = "-"
                            End If
                        End If
                    End If
                    
                    h$ = h$ + h2$ + vbTab
                End If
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
    
Call DruckeSummenZeilen(AlleZeilen%)

If (ErstZeile% = 0) Then
'    Call DruckBezugSumme
    Call DruckFuss(False)
    Printer.EndDoc
End If

aDruckeArtikelListe% = Not (ErstZeile%)
                
Call StopAnimation(Me)

Call DefErrPop
End Function

Function DruckeSummenZeilen%(AlleZeilen%)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("DruckeSummenZeilen%")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
Select Case DefErrAnswer(Err.Source, Err.Number, Err.Description, DefErrModul)
Case vbRetry
  Resume
Case vbIgnore
  Resume Next
End Select
End
DefErrEnd:
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Dim i%, j%, Y%, AbRow%
Dim GesBreite&
Dim h$

If (DruckAuswahlErg% = 0) Then
    Y% = Printer.CurrentY
    GesBreite& = DruckSpalte(AnzDruckSpalten% - 1).StartX + DruckSpalte(AnzDruckSpalten% - 1).BreiteX
    Printer.Line (DruckSpalte(0).StartX, Y%)-(GesBreite&, Y%)
    
    Y% = Printer.CurrentY
    Printer.CurrentY = Y% + 60
End If

Call ActProgram.DruckeSummenZeilen(AlleZeilen%)

Call DefErrPop
End Function

Sub SucheInListe()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("SucheInListe")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
Select Case DefErrAnswer(Err.Source, Err.Number, Err.Description, DefErrModul)
Case vbRetry
  Resume
Case vbIgnore
  Resume Next
End Select
End
DefErrEnd:
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Dim i%, gef%, StartRow%, SuchModus%
Dim h$, Such$

StartRow% = 0
SuchBegriff$ = ""

SuchSpalte% = 0
If (SortCols%(0) > 0) Then
    SuchSpalte% = SortCols%(0)
End If

Do
    Load frmArtPflegeSuche
    Call ArtPflegeSucheBefüllen
    frmArtPflegeSuche.Show 1
    If (SuchBegriff$ = "") Then
        Exit Do
    End If
    
    Such$ = SuchBegriff$
    
    SuchModus% = ActProgram.SortTyp(SuchSpalte% + 1)
    If (SuchModus% = 2) Then
        Such$ = "20" + Right$(Such$, 2) + Mid$(Such$, 3, 2) + Left$(Such$, 2)
    End If

    gef% = 0
    With flxarbeit(0)
        For i% = (StartRow% + 1) To (.Rows - 1)
            h$ = Trim(.TextMatrix(i%, SuchSpalte%))
            If (SuchModus% = 0) Then
                If (InStr(Left$(UCase(h$), Len(Such$)), Such$) > 0) Then
                    gef% = i%
                    Exit For
                End If
            ElseIf (SuchModus% = 1) Then
                If (Val(h$) = Val(Such$)) Then
                    gef% = i%
                    Exit For
                End If
            Else
                h$ = "20" + Right$(h$, 2) + Mid$(h$, 3, 2) + Left$(h$, 2)
                If (Such$ <= h$) Then
                    gef% = i%
                    Exit For
                End If
            End If
        Next i%

        If (gef% > 0) Then
            .row = gef%

            If (.row < .TopRow) Then
                .TopRow = .row
            Else
'                If (.row >= (.TopRow + opBereich.ArbeitAnzZeilen - 2)) Then
'                    .TopRow = .row - opBereich.ArbeitAnzZeilen + 2
'                End If
                If (.row >= (.TopRow + iArbeitAnzZeilen% - 2)) Then
                    .TopRow = .row - iArbeitAnzZeilen% + 2
                End If
            End If

            .col = 0
            .ColSel = .Cols - 1
        Else
            Exit Do
        End If

        StartRow% = gef%
    End With
Loop

Call DefErrPop
End Sub

Sub ArtPflegeSucheBefüllen()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("ArtPflegeSucheBefüllen")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
Select Case DefErrAnswer(Err.Source, Err.Number, Err.Description, DefErrModul)
Case vbRetry
  Resume
Case vbIgnore
  Resume Next
End Select
End
DefErrEnd:
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Dim i%, lInd%
Dim h$

frmArtPflegeSuche.cboSuche(0).Clear
With flxarbeit(0)
    For i% = 2 To (.Cols - 1)
        If (.ColWidth(i%) > 0) Then
            h$ = Trim(.TextMatrix(0, i%))
            If (h$ <> "") Then
                h$ = h$ + Space$(100) + Str$(i%) + Space$(5) + Str$(ActProgram.SortTyp(i% + 1))
                frmArtPflegeSuche.cboSuche(0).AddItem h$
            End If
        End If
    Next i%
End With
With frmArtPflegeSuche.cboSuche(0)
    lInd% = 0
    h$ = Space$(2) + Str$(SuchSpalte%) + Space$(2)
'    If (SuchBegriff$ <> "") Then
        For i% = 0 To (.ListCount - 1)
            If (InStr(.List(i%), h$) > 0) Then
                lInd% = i%
                Exit For
            End If
        Next i%
'    End If
    .ListIndex = lInd%
End With

Call DefErrPop
End Sub

Sub AbschlussArtikelListe()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("AbschlussArtikelListe")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
Select Case DefErrAnswer(Err.Source, Err.Number, Err.Description, DefErrModul)
Case vbRetry
  Resume
Case vbIgnore
  Resume Next
End Select
End
DefErrEnd:
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Dim i%, lInd%, ROWALIST%, MENGLIST%
Dim h$, sMengList$
Dim s$, pzn$, OpenChar$
Dim ListArtRec As ListArtStruct

h$ = "Selektierte "
If (ProgrammTyp% = 0) Then
    h$ = h$ + "Artikel"
Else
    h$ = h$ + "Kunden"
End If
h$ = h$ + " ausdrucken ?"

If (MessageBox(h$, vbQuestion Or vbYesNo Or vbDefaultButton1) = vbYes) Then
    Call DruckeArtikelListe(False)
End If

frmArtPflegeAbschluss.Show 1
If (DatenPflegeErg% <= 0) Then
    Call DefErrPop: Exit Sub
End If

If (DatenPflegeErg% = 5) Then
    Me.MousePointer = vbHourglass

    sMengList$ = "menglist.dat"
    On Error Resume Next
    Kill sMengList$
    On Error GoTo DefErr
    
    MENGLIST% = FileOpen(sMengList$, "RW")
    With flxarbeit(0)
        For i% = 1 To (.Rows - 1)
            If (Trim(.TextMatrix(i%, 0) <> "")) Then
                pzn$ = .TextMatrix(i%, 2)
                    
                If (ArtikelDbOk) Then
                    SqlStr$ = "SELECT * FROM ARTIKEL WHERE PZN = " + pzn
                    SqlStr = SqlStr + " AND LagerKz<>0"
                    FabsErrf = Artikel.OpenRecordset(ArtikelAdoRec, SqlStr)
                Else
                    FabsErrf% = ast.IndexSearch(0, pzn$, FabsRecno&)
                    If (FabsErrf% = 0) Then
                        ast.GetRecord (FabsRecno& + 1)
                        FabsErrf% = ass.IndexSearch(0, pzn, FabsRecno&)
                    End If
                    If (FabsErrf% = 0) Then
                        ass.GetRecord (FabsRecno& + 1)
                    End If
                End If
                If (FabsErrf% = 0) Then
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
                        
                        .Rez = ast.Rez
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
                    Put #MENGLIST%, , ListArtRec
                End If
            End If
        Next i%
    End With
    Close #MENGLIST%
    
    Me.MousePointer = vbNormal
ElseIf (DatenPflegeErg% = 4) Then
    s = "DatenpflegeListe"
    OpenChar$ = AuslagerungsListenName$(s$, "Art")
    If (OpenChar = "") Then
        Call DefErrPop: Exit Sub
    End If

    Me.MousePointer = vbHourglass
    ROWALIST% = FileOpen(CurDir + "\rowa\" + s$ + ".ART", OpenChar$)
    With flxarbeit(0)
        For i% = 1 To (.Rows - 1)
            If (Trim(.TextMatrix(i%, 0) <> "")) Then
                pzn$ = .TextMatrix(i%, 2)
                
                If (ArtikelDbOk) Then
                    SqlStr$ = "SELECT * FROM ARTIKEL WHERE PZN = " + pzn
                    SqlStr = SqlStr + " AND LagerKz<>0"
                    FabsErrf = Artikel.OpenRecordset(ArtikelAdoRec, SqlStr)
                Else
                    FabsErrf% = ass.IndexSearch(0, pzn, FabsRecno&)
                    If (FabsErrf% = 0) Then
                        ass.GetRecord (FabsRecno& + 1)
                    End If
                End If
                If (FabsErrf% = 0) Then
                    Print #ROWALIST%, pzn + Format(ass.poslag, "0000")
                End If
            End If
        Next i%
    End With
    Close #ROWALIST%
    Me.MousePointer = vbNormal

ElseIf (DatenPflegeErg% = 3) Then
    frmArtPflegeRetouren.Show 1
ElseIf (DatenPflegeErg% = 6) Then
    Me.MousePointer = vbHourglass
    
    rk.OpenDatei
    If (rk.DateiLen = 0) Then
        rk.erstmax = 0
        rk.erstlief = 0
        rk.erstcounter = 0
        rk.erstrest = String(rk.DateiLen, 0)
        rk.PutRecord (1)
    End If

    With flxarbeit(0)
        For i% = 1 To (.Rows - 1)
            If (Trim(.TextMatrix(i%, 0) <> "")) Then
                Call NeuerRückkaufDS(.TextMatrix(i%, 2))
            End If
        Next i%
    End With

    rk.CloseDatei
    
    Me.MousePointer = vbNormal
Else
    If (ProgrammTyp% = 0) Then
        If (DatenPflegeErg% = 2) Then
            If (ArtikelDbOk) Then
                ArtikelInMerkzettel% = (MessageBox("Artikel in den Merkzettel stellen ?", vbQuestion Or vbYesNo Or vbDefaultButton1) = vbYes)
            Else
                ArtikelInMerkzettel% = (MessageBox("Lieferdaten der letzten 12 Monate in Merkzettel stellen ?", vbQuestion Or vbYesNo Or vbDefaultButton1) = vbYes)
            End If
        End If
    End If

    Me.MousePointer = vbHourglass
    With flxarbeit(0)
        For i% = 1 To (.Rows - 1)
            If (Trim(.TextMatrix(i%, 0) <> "")) Then
                If (AbschlussArtikelZeile(.TextMatrix(i%, 2)) = 0) Then
                    Exit For
                End If
            End If
        Next i%
    End With
    Me.MousePointer = vbNormal
End If

h$ = "Selektierte "
If (ProgrammTyp% = 0) Then
    h$ = h$ + "Artikel"
Else
    h$ = h$ + "Kunden"
End If
h$ = h$ + " aus der Liste entfernen ?"
If (MessageBox(h$, vbQuestion Or vbYesNo Or vbDefaultButton1) = vbYes) Then
    With flxarbeit(0)
        .Redraw = False
        i% = 1
        Do
            If (i% >= .Rows) Then
                Exit Do
            End If
            
            If (Trim(.TextMatrix(i%, 0) <> "")) Then
                If (.Rows = 2) Then
                    .Rows = 1
                Else
                    .RemoveItem i%
                End If
            Else
                i% = i% + 1
            End If
        Loop
    
        If (.Rows = .FixedRows) Then
            .AddItem vbTab + vbTab + vbTab + "(leere Liste)"
        End If
        .row = .FixedRows
        .col = 3
        .RowSel = .Rows - 1
        .ColSel = 5
        .Sort = 5
    
        AnzSortCols% = 3
        SortCol% = 3
        SortCols%(0) = 3
        SortCols%(1) = 4
        SortCols%(2) = 5
        
        .FillStyle = flexFillRepeat
'        .row = 0
'        .col = 0
'        .RowSel = .row
'        .ColSel = .Cols - 1
'        .CellFontBold = False
        .row = 0
        .col = SortCol%
        .RowSel = .row
        .ColSel = .col
'        .CellFontBold = True
'        .CellBackColor = RGB(255, 170, 120) ' vbMagenta
        .FillStyle = flexFillSingle
        
        .row = .FixedRows
        .col = 0
        .ColSel = .Cols - 1
    
        .Redraw = True
    End With
    
    Call ActProgram.SumArtikelListe
End If

Call DefErrPop
End Sub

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

'Function AbschlussArtikelZeile%(pzn$)
''DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
'Call DefErrFnc("AbschlussArtikelZeile%")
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
'Dim i%, lm%, ldat%, VnumLen%
'Dim Asatz&, Ssatz&, lKuNr&, KuNr&
'Dim NewMatch$, NewEan$, sKurz$, hPzn$, sDebug$, txt$, h2$, OrgMatch$, OrgVersNr$, OrgEan$, NewVersNr$
'Dim AbLieferDatum As Date
'Dim MatchArt As clsMatchArtikel
'Dim MatchHilfsTaxe As clsMatchHilfsTaxe
'
'AbschlussArtikelZeile% = True
'
'If (ProgrammTyp% = 0) Then
'    If (DatenPflegeErg% = 2) Then
'        If (ArtikelDbOk) Then
'            If (ArtikelInMerkzettel%) Then
'                SQLStr = "UPDATE Artikel SET"
'                SQLStr = SQLStr + " LagerKz=" + CStr(0)
'                SQLStr = SQLStr + " WHERE Pzn=" + pzn$
'                Call Artikel.ActiveConn.Execute(SQLStr, lRecs&, adExecuteNoRecords)
'            Else
'                If (Artikel.SqlServerDB) Then
'                    SQLStr$ = "DELETE ARTIKEL WHERE Pzn=" + pzn
'                    Call Artikel.ActiveConn.Execute(SQLStr, lRecs, adExecuteNoRecords)
'                    SQLStr$ = "DELETE ABGABEN WHERE Pzn=" + pzn
'                    Call Artikel.ActiveConn.Execute(SQLStr, lRecs, adExecuteNoRecords)
'                    SQLStr$ = "DELETE Lieferungen WHERE Pzn=" + pzn
'                    Call Artikel.ActiveConn.Execute(SQLStr, lRecs, adExecuteNoRecords)
'                Else
'                    SQLStr$ = "DELETE * FROM ARTIKEL WHERE Pzn=" + pzn
'                    Call Artikel.ActiveConn.Execute(SQLStr, lRecs, adExecuteNoRecords)
'                    SQLStr$ = "DELETE * FROM ABGABEN WHERE Pzn=" + pzn
'                    Call Artikel.ActiveConn.Execute(SQLStr, lRecs, adExecuteNoRecords)
'                    SQLStr$ = "DELETE * FROM Lieferungen WHERE Pzn=" + pzn
'                    Call Artikel.ActiveConn.Execute(SQLStr, lRecs, adExecuteNoRecords)
'                End If
'            End If
'        Else
'            Set MatchArt = New clsMatchArtikel
'            Call MatchArt.InitMatch
'
'            FabsErrf% = ast.IndexSearch(0, pzn$, FabsRecno&)
'            If (FabsErrf% = 0) Then
'                Asatz& = FabsRecno&
'                ast.GetRecord (FabsRecno& + 1)
'                txt$ = ast.kurz + ast.meng + " " + ast.meh
'
'                FabsErrf% = ast.IndexDelete(0, Asatz&, pzn$, FabsRecno&)
'                If (FabsErrf% = 0) Then
'                    sKurz$ = ast.kurz + ast.meng + ast.meh
'                    If (para.Land = "D") Then
'                        sKurz$ = sKurz$ + vbTab + ast.Vnr
'                    End If
'                    NewMatch$ = MatchArt.MakeMatchCode(sKurz$, 2)
'                    h2$ = Mid$(NewMatch, 11, 3)
'                    Call CharToOem(NewMatch$, NewMatch$)
'                    If (para.Land = "D") Then
'                        Mid$(NewMatch$, 11, 3) = h2$
'                    End If
'
'                    FabsErrf% = ast.IndexDelete(1, Asatz&, NewMatch$, FabsRecno&)
'                End If
'                If (FabsErrf% = 0) Then
'                    If (para.Land = "A") Then
'                        sKurz$ = Left$(ast.kurz, 10)
'                        NewMatch$ = MatchArt.MakeMatchCode(sKurz$, 1)
'                        Call CharToOem(NewMatch$, NewMatch$)
'                        NewMatch$ = Left$(NewMatch$ + Space$(6), 6) + MatchArt.MakeVnum(ast.Vnr)
'
'                        FabsErrf% = ast.IndexDelete(2, Asatz&, NewMatch$, FabsRecno&)
'                    End If
'                End If
'
'                If (FabsErrf% <> 0) Then
'                    sDebug$ = "Löschen nicht durchführbar! Bitte Artikeldaten reorganisieren!"
'                    Call MessageBox(sDebug$, vbOKOnly Or vbCritical)
'                    Call DefErrPop: Exit Function
'                End If
'
'                Call ast.DeleteRecord(Asatz& + 1)
'            End If
'
'
'            FabsErrf% = ass.IndexSearch(0, pzn$, FabsRecno&)
'            If (FabsErrf% = 0) Then
'                Ssatz& = FabsRecno&
'                ass.GetRecord (FabsRecno& + 1)
'
'                If (ArtikelInMerkzettel%) Then
'                    AbLieferDatum = Format(Now, "DD.MM") + "." + Format(Year(Now) - 1, "0000")
'                    For i% = 0 To 4
'                        ldat% = ass.lldat(i%)
'                        If (ldat% > 0) Then
'                            h2$ = sDate(ldat%)
'                            If (DateDiff("d", AbLieferDatum, Left$(h2$, 2) + "." + Mid$(h2$, 3, 2) + ".20" + Mid$(h2$, 5, 2)) >= 0) Then
'                                lm% = ass.llrm(i%) + ass.llnm(i%)
'                                If (lm% > 0) Then
'                                    Call InsertArtikelInMerkzettel(pzn$, txt$, ldat%, ldat%, ass.llief(i%), lm%)
'                                End If
'                            End If
'                        End If
'                    Next i%
'                End If
'
'                FabsErrf% = ass.IndexDelete(0, Ssatz&, pzn$, FabsRecno&)
'                If (FabsErrf% = 0) Then
'                    NewEan$ = CheckEan$(ass.ean)
'                    FabsErrf% = ass.IndexDelete(1, Ssatz&, NewEan$, FabsRecno&)
'                End If
'
'                If (FabsErrf% <> 0) Then
'                    sDebug$ = "Löschen nicht durchführbar! Bitte Statistikdaten reorganisieren!"
'                    Call MessageBox(sDebug$, vbOKOnly Or vbCritical)
'                    Call DefErrPop: Exit Function
'                End If
'
'                Call ass.DeleteRecord(Ssatz& + 1)
'            End If
'        End If
'    Else
'        If (ArtikelDbOk) Then
'            SQLStr = "UPDATE Artikel SET"
'            SQLStr = SQLStr + " halt='" + "S" + "'"
'            SQLStr = SQLStr + " WHERE Pzn=" + pzn$
'            Call Artikel.ActiveConn.Execute(SQLStr, lRecs&, adExecuteNoRecords)
'        Else
'            FabsErrf% = ass.IndexSearch(0, pzn$, FabsRecno&)
'            If (FabsErrf% = 0) Then
'                ass.GetRecord (FabsRecno& + 1)
'                ass.halt = "S"
'                ass.PutRecord (FabsRecno& + 1)
'            End If
'        End If
'    End If
'Else
'    KuNr = Val(pzn$)
'    lKuNr& = KuNr
'
'    If (KundenDbOk) Then
'        If (DatenPflegeErg% = 1) Then
'            SQLStr$ = "DELETE * FROM ZahlungsKonditionen WHERE KundenNr =" + Str$(lKuNr)
'            KundenDB.Execute (SQLStr$)
'            SQLStr$ = "DELETE * FROM AdressenZusatz WHERE KundenNr =" + Str$(lKuNr)
'            KundenDB.Execute (SQLStr$)
'            SQLStr$ = "DELETE * FROM Kunden WHERE KundenNr =" + Str$(lKuNr)
'            KundenDB.Execute (SQLStr$)
'        End If
'
'        SQLStr$ = "DELETE * FROM Bezug"
'        SQLStr$ = SQLStr$ + " WHERE KundenNr =" + Str$(lKuNr)
'        KunBezugDB.Execute (SQLStr$)
'    Else
'        If (DatenPflegeErg% = 1) Then
'            kund.GetRecord (KuNr + 1)
'            kundzus.GetRecord (KuNr + 1)
'
'            VnumLen% = 10
'            If (para.Land = "D") Then
'                VnumLen% = 12
'            End If
'
'            OrgMatch$ = kund.kurz
'            Call CharToOem(OrgMatch$, OrgMatch$)
'
'            OrgVersNr$ = kundzus.Vnr
'            If (Val(OrgVersNr$) = 0) Then
'                If (Trim(OrgVersNr) <> "0") Then
'                    OrgVersNr$ = Space$(VnumLen%)
'                End If
'            End If
'
'            OrgEan$ = kundzus.ean
'            If (Val(OrgEan$) = 0) Then
'                OrgEan$ = Space$(13)
'            End If
'
'            kund.DeleteRecord (KuNr + 1)
'
'            NewMatch$ = Space$(6)
'            FabsErrf% = kund.IndexReplace(0, lKuNr&, OrgMatch$, NewMatch$, FabsRecno&)
'            If (FabsErrf% = 0) Then
'                kundzus.DeleteRecord (KuNr + 1)
'
'                If (para.Land = "D") Then
'                    NewVersNr$ = Space$(12)
'                    FabsErrf% = kund.IndexReplace(1, lKuNr&, OrgVersNr$, NewVersNr$, FabsRecno&)
'                End If
'            End If
'
'            If (FabsErrf% = 0) Then
'                If (para.KuEan) Then
'                    NewEan$ = Space$(13)
'                    FabsErrf% = kund.IndexReplace(2, lKuNr&, OrgEan$, NewEan$, FabsRecno&)
'                End If
'            End If
'
'            If (FabsErrf% <> 0) Then
'                sDebug$ = "Löschen nicht durchführbar! Bitte Kundendaten reorganisieren!"
'                Call MessageBox(sDebug$, vbOKOnly Or vbCritical)
'
'                AbschlussArtikelZeile% = 0
'                Call DefErrPop: Exit Function
'            End If
'        End If
'
'        Call KunBezugLöschen(KuNr)
'    End If
'End If
'
'Call DefErrPop
'End Function
'
'Sub InsertArtikelInMerkzettel(pzn$, text$, DAT%, dt%, Lief%, lm%)
''DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
'Call DefErrFnc("InsertArtikelInMerkzettel")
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
'Dim i%, STAMMLOS%, Version%
'Dim MzMax&
'Dim satz!, xrec!, xrec1!
'Dim h$, feld$, match$, Cmnd$, ch$, SQLStr$
'
'SQLStr$ = "SELECT * FROM TAXE WHERE PZN = " + SqlPzn(pzn$)
''Set TaxeRec = TaxeDB.OpenRecordset(SQLStr$)
'On Error Resume Next
'TaxeRec.Close
'Err.Clear
'On Error GoTo DefErr
'TaxeRec.Open SQLStr, taxeAdoDB.ActiveConn
'If (TaxeRec.EOF = False) Then text$ = UCase(text$)
'
'Set MerkzettelRec = MerkzettelDB.OpenRecordset("Merkzettel", dbOpenTable)
'MerkzettelRec.index = "Pzn"
'
'MerkzettelRec.AddNew
'
'MerkzettelRec!pzn = pzn$
'MerkzettelRec!txt = text$
'MerkzettelRec!BestellDatum = MakeDateStr$(DAT%)
'MerkzettelRec!LieferDatum = MakeDateStr$(dt%)
'MerkzettelRec!Lief = Lief%
'MerkzettelRec!lm = lm%
'MerkzettelRec!loesch = 0
'
'MerkzettelRec.Update
'
'Call DefErrPop
'End Sub

'Function CheckEan$(xEAN$)
''DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
'Call DefErrFnc("CheckEan$")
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
'Dim ret$
'
'ret$ = Trim(xEAN$)
'If (InStr(ret$, "\") > 0) Or (InStr(ret$, Chr$(0)) > 0) Then
'    ret$ = ""
'End If
'CheckEan$ = Right$(Space$(13) + ret$, 13)
'
'Call DefErrPop
'End Function

Sub LöschePoolArtikel()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("LöschePoolArtikel")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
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

h$ = "Selektierte Artikel ausdrucken ?"
If (MessageBox(h$, vbQuestion Or vbYesNo Or vbDefaultButton1) = vbYes) Then
    Call DruckeArtikelListe(False)
End If

h$ = "Selektierte Artikel aus dem Artikel-Pool entfernen ?"
If (MessageBox(h$, vbQuestion Or vbYesNo Or vbDefaultButton1) = vbYes) Then
    With flxarbeit(0)
        For i% = .FixedRows To (.Rows - 1)
            If (Trim(.TextMatrix(i%, 0) <> "")) Then
                SqlStr$ = "DELETE * FROM ArtPool WHERE Pzn=" + .TextMatrix(i%, 2)
                PoolDB.Execute (SqlStr$)
            End If
        Next i%
    End With
    Call PoolPflegeListe
End If

Call DefErrPop
End Sub

Sub PoolArtikelListe()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("PoolArtikelListe")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
Select Case DefErrAnswer(Err.Source, Err.Number, Err.Description, DefErrModul)
Case vbRetry
  Resume
Case vbIgnore
  Resume Next
End Select
End
DefErrEnd:
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Dim i%, j%, lInd%
Dim h$, pzn$
Dim PoolRec2 As Recordset

h$ = "Selektierte Artikel ausdrucken ?"
If (MessageBox(h$, vbQuestion Or vbYesNo Or vbDefaultButton1) = vbYes) Then
    Call DruckeArtikelListe(False)
End If

frmArtPflegeAbschluss.Show 1
If (DatenPflegeErg% = 1) Or (DatenPflegeErg% = 2) Then
    If (DatenPflegeErg% = 1) Then
        h$ = "Selektierte Artikel in den Artikel-Pool einfügen ?"
    Else
        h$ = "Liste '" + AktListenName + "' im Artikel-Pool aktualisieren"
    End If
    If (MessageBox(h$, vbQuestion Or vbYesNo Or vbDefaultButton1) = vbYes) Then
        Set PoolRec2 = PoolDB.OpenRecordset("ArtPool", dbOpenTable)
        PoolRec2.index = "Unique"
        
        If (DatenPflegeErg% = 2) And (AktListenNr > 0) Then
            SqlStr$ = "DELETE * FROM ArtPool WHERE ListenId =" + Str$(AktListenNr)
            PoolDB.Execute (SqlStr$)
        End If
        
        With flxarbeit(0)
            For i% = .FixedRows To (.Rows - 1)
                If (Trim(.TextMatrix(i%, 0) <> "")) Then
                    pzn = .TextMatrix(i%, 2)
                    SqlStr$ = "SELECT * FROM ArtPool WHERE Pzn=" + SqlPzn(pzn$, 0)
                    Set PoolRec = PoolDB.OpenRecordset(SqlStr$)
                    If (PoolRec.EOF) Then
                        PoolRec2.AddNew
                        PoolRec2!pzn = Val(pzn$)
                        PoolRec2!ListenId = AktListenNr
                        PoolRec2!ListenName = AktListenName
                        PoolRec2.Update
                    End If
                End If
            Next i%
        
            .ColWidth(3) = .ColWidth(3) + .ColWidth(0)
            .ColWidth(0) = 0
        End With
                
        ProgrammTyp = 2
        Call PoolPflegeListe
    End If
ElseIf (DatenPflegeErg% = 3) Then
    frmPoolTexte.Show 1
    If (PoolText <> "") Then
        With flxarbeit(0)
            For i% = .FixedRows To (.Rows - 1)
                If (Trim(.TextMatrix(i%, 0) <> "")) Then
                    pzn = .TextMatrix(i%, 2)
        
                    If (ArtikelDbOk) Then
                        If (Artikel.SqlServerDB) Then
                            SqlStr$ = "DELETE ArtikelInfo WHERE Pzn = " + pzn
                        Else
                            SqlStr$ = "DELETE * FROM ArtikelInfo WHERE Pzn = " + pzn
                        End If
                        Call Artikel.ActiveConn.Execute(SqlStr, lRecs, adExecuteNoRecords)
                        
                        For j = 1 To 5
                            h = Trim(arttext.zusatz(j - 1))
                            If (h <> "") Then
                                SqlStr = "INSERT INTO ArtikelInfo (Pzn,LaufNr,TextZeile)"
                                SqlStr = SqlStr + " VALUES (" + pzn + "," + CStr(j) + "," + "'" + SqlString(h) + "'"
                                SqlStr = SqlStr + ")"
                                Call Artikel.ActiveConn.Execute(SqlStr, lRecs, adExecuteNoRecords)
                            End If
                        Next j
                        FabsErrf = 0
                    Else
                        FabsErrf% = arttext.IndexSearch(0, pzn$, FabsRecno&)
                        If (FabsErrf% = 0) Then
                        Else
                            FabsErrf% = arttext.IndexInsert(0, pzn$, FabsRecno&)
                        End If
                        If (FabsErrf% = 0) Then
                            arttext.pzn = pzn$
                            Call arttext.PutRecord(FabsRecno& + 1)
                        End If
                    End If
                End If
            Next i%
        
            .ColWidth(3) = .ColWidth(3) + .ColWidth(0)
            .ColWidth(0) = 0
        End With
                
        ProgrammTyp = 2
        Call PoolPflegeListe
    End If
End If

Call DefErrPop
End Sub

'Sub KunBezugLöschen(KuNr&)
''DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
'Call DefErrFnc("KunBezugLöschen")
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
'Dim Erst%
'Dim AltRecno&
'Dim key$, AltKey$
'
'key$ = Right$(Space$(5) + Format(KuNr, "0"), 5)
'
'Erst% = True
'Do
'    If (Erst%) Then
'        FabsErrf% = kundBezug.IndexGeneric(0, key$, FabsRecno&)
'        Erst% = 0
'    Else
'        FabsErrf% = kundBezug.IndexNext(0, AltRecno&, AltKey$, FabsRecno&)
'    End If
'
'    If (FabsErrf% <> 0) Then
'        Exit Do
'    End If
'
'    AltRecno& = FabsRecno&
'    AltKey$ = GetLastKey(26)
'
'    If (Left$(AltKey$, 5) <> key$) Then
'        Exit Do
'    End If
'
'    kundBezug.DeleteRecord (FabsRecno& + 1)
'    FabsErrf% = kundBezug.IndexDelete(0, AltRecno&, AltKey$, FabsRecno&)
'
'    If (FabsErrf% <> 0) Then
'        Exit Do
'    End If
'Loop
'
'Call DefErrPop
'End Sub

Sub LöscheKundenBezüge()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("LöscheKundenBezüge")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
Select Case DefErrAnswer(Err.Source, Err.Number, Err.Description, DefErrModul)
Case vbRetry
  Resume
Case vbIgnore
  Resume Next
End Select
End
DefErrEnd:
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Dim iJahr%
Dim Erst%
Dim AltRecno&
Dim h$, key$, AltKey$

h$ = Format(Year(Now) - 2002, "00")
Do
    h$ = Trim(MyInputBox("Bezüge aller Kunden löschen bis inkl. (JJ):", "Löschen der Kunden-Bezüge", h$))
    If (h$ = "") Then
        Call DefErrPop: Exit Sub
    End If
    
    iJahr% = Val(h$)
    If (iJahr% > 0) And (iJahr% < 100) Then
        Exit Do
    End If
Loop

iJahr% = iJahr% + 2000
If (iJahr% > Year(Now)) Then
    iJahr% = iJahr% - 100
End If
LöschenBisDat = "31.12." + Format(iJahr%, "0000")

h$ = "Die Bezüge aller Kunden bis inkl. " + Format(LöschenBisDat, "DD.MM.YYYY") + " löschen ?"
If (MessageBox(h$, vbQuestion Or vbYesNo Or vbDefaultButton2, "Löschen der Kunden-Bezüge") = vbYes) Then
    FortschrittModus% = 1
    frmFortschritt3.Show 1
End If
    
Call DefErrPop
End Sub

Sub KundenBezügeAction()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("KundenBezügeAction")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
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
Dim i&, MaxDS&, AltRecno&, lAnzGef&
Dim AbStr$, AbStr1$, AbStr2$, LlStr$, VerfallAbStr$, VerfallBisStr$
Dim NettoVk#, RohAufschlag#
Dim h$, key$, AltKey$, pzn$, s$, s1$, vbm$, KuLa$, jj$, VerfallDatei$
Dim BezugsDat As Date

Dim Prozent!, StartZeit!, Dauer!, GesamtDauer!, RestDauer!

If (KundenDbOk) Then
    SqlStr$ = "DELETE * FROM Bezug"
    SqlStr$ = SqlStr$ + " WHERE Datum <= DateValue('" + Format(LöschenBisDat, "DD.MM.YYYY") + "')"
    KunBezugDB.Execute (SqlStr$)
Else
    kundBezug.GetFirstRecord
    MaxDS& = kundBezug.erstmax
    
    frmFortschritt3.Caption = "Löschen der Kunden-Bezüge"
    frmFortschritt3.lblBestVorsStatus(1).Caption = "Anzahl Gelöscht"
    
    frmFortschritt3!prgBestVors.Max = MaxDS&
    StartZeit! = Timer
    lAnzGef& = 0
    
    i = 0
    FabsErrf% = kundBezug.IndexFirst(0, FabsRecno&)
    Do
        If (FabsErrf% <> 0) Then
            Exit Do
        End If
    
        AltRecno& = FabsRecno&
        AltKey$ = GetLastKey(26)
            
        kundBezug.GetRecord (FabsRecno + 1)
    
        h$ = DecodOpDatum(sDate(kundBezug.DATUM))
        If (h$ <> "") Then
            BezugsDat = h$
            If (DateDiff("d", BezugsDat, LöschenBisDat) >= 0) Then
                kundBezug.DeleteRecord (FabsRecno& + 1)
                FabsErrf% = kundBezug.IndexDelete(0, AltRecno&, AltKey$, FabsRecno&)
                
                If (FabsErrf% <> 0) Then
                    Exit Do
                End If
                
                lAnzGef& = lAnzGef& + 1
            End If
        End If
        
        i = i + 1
        If (i Mod 100 = 0) Then
            frmFortschritt3!lblBestVorsStatusWert(0).Caption = i
            frmFortschritt3!lblBestVorsStatusWert(1).Caption = lAnzGef&
            Dauer! = Timer - StartZeit!
            frmFortschritt3!lblBestVorsDauerWert(0).Caption = Format$(Dauer! \ 60, "##0") + ":" + Format$(Dauer! Mod 60, "00")
            Prozent! = (i / MaxDS&) * 100!
            If (Prozent! > 0) Then
                GesamtDauer! = (Dauer! / Prozent!) * 100!
            Else
                GesamtDauer! = Dauer!
            End If
            RestDauer! = GesamtDauer! - Dauer!
            frmFortschritt3!lblBestVorsDauerWert(1).Caption = Format$(RestDauer! \ 60, "##0") + ":" + Format$(RestDauer! Mod 60, "00")
            frmFortschritt3!prgBestVors.Value = i
            frmFortschritt3!lblBestVorsProzent.Caption = Format$(Prozent!, "##0") + " %"
            
            h$ = Format$(Prozent!, "##0") + " %"
            With frmFortschritt3!picBestVorsProgress
                .Cls
                .CurrentX = (.ScaleWidth - .TextWidth(h$)) \ 2
                .CurrentY = (.ScaleHeight - .TextHeight(h$)) \ 2
                frmFortschritt3!picBestVorsProgress.Print h$
                frmFortschritt3!picBestVorsProgress.Line (0, 0)-((Prozent! * .ScaleWidth) \ 100, .ScaleHeight), vbHighlight, BF
    '                Call BitBlt(.hdc, 0, 0, .ScaleWidth, .ScaleHeight, .hdc, 0, 0, &HCC0020)
            End With
            
            DoEvents
            If (FortschrittAbbruch% = True) Then
                Exit Do
            End If
        End If
        
        FabsErrf% = kundBezug.IndexNext(0, AltRecno&, AltKey$, FabsRecno&)
    Loop
End If

Call DefErrPop
End Sub

Sub KundenVipAction()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("KundenVipAction")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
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
Dim AnzVerfall%, heute%, ok%, AnzGef%, jahr%, ind%
Dim AbInt%, AbInt1%, AbInt2%, LlInt%
Dim i&, l&, MaxDS&, AltRecno&, lAnzGef&
Dim AbStr$, AbStr1$, AbStr2$, LlStr$, VerfallAbStr$, VerfallBisStr$
Dim NettoVk#, RohAufschlag#
Dim h$, key$, AltKey$, pzn$, s$, s1$, vbm$, KuLa$, jj$, VerfallDatei$
Dim BezugsDat As Date

Dim Prozent!, StartZeit!, Dauer!, GesamtDauer!, RestDauer!

If (KundenDbOk) Then
    For j% = 0 To 4
        VIPumsatz = 0
        VIPspanne = 0
        
        h$ = Space$(20)
        key$ = "Klasse" + Format(j% + 1, "0")
        l& = GetPrivateProfileString("VIPkunden", key$, h$, h$, 21, CurDir + "\winop.ini")
        h$ = Left$(h$, l&)
        
        If (Trim(h$) <> "") Then
            ind% = InStr(h$, ",")
            If (ind% > 0) Then
                VIPumsatz = xVal(Left$(h$, ind% - 1))
                VIPspanne = xVal(Mid$(h$, ind% + 1))
            End If
        End If
        With VIPklassen(j%)
            .Umsatz = VIPumsatz
            .Spanne = VIPspanne
        End With
    Next j%
    
    For j% = 0 To 5
        VIPanzahl(j%) = 0
    Next j%

    jahr% = Year(Now) - 2000
    JahresGrenzen%(0, 0) = iDate("0101" + Format(jahr%, "00"))
    JahresGrenzen%(0, 1) = iDate("3112" + Format(jahr%, "00"))
    JahresGrenzen%(1, 0) = iDate("0101" + Format(jahr% - 1, "00"))
    JahresGrenzen%(1, 1) = iDate("3112" + Format(jahr% - 1, "00"))
    
    Dat010407 = iDate("010407")
    
    Set KundenRec = KundenDB.OpenRecordset("Kunden", dbOpenTable)
    KundenRec.index = "KundenNr"
    KundenRec.MoveFirst
    
    MaxDS& = MyRecordCount(KundenDB, "Kunden")
    
    frmFortschritt3.Caption = "Ermitteln des VIP-Status"
    frmFortschritt3.lblBestVorsStatus(1).Caption = "Anzahl Gefunden"
    frmFortschritt3.lblBestVorsStatus(1).Width = frmFortschritt3.lblBestVorsStatus(0).Width
    
    frmFortschritt3!prgBestVors.Max = MaxDS&
    StartZeit! = Timer
    lAnzGef& = 0
    
    Do
        If (KundenRec.EOF) Then
            Exit Do
        End If
    
        Call CalcKundenUmsätze(KundenRec!KundenNr)
        lAnzGef& = lAnzGef& + 1
        
        i = i + 1
        If (i Mod 100 = 0) Then
            frmFortschritt3!lblBestVorsStatusWert(0).Caption = i
            frmFortschritt3!lblBestVorsStatusWert(1).Caption = lAnzGef&
            Dauer! = Timer - StartZeit!
            frmFortschritt3!lblBestVorsDauerWert(0).Caption = Format$(Dauer! \ 60, "##0") + ":" + Format$(Dauer! Mod 60, "00")
            Prozent! = (i / MaxDS&) * 100!
            If (Prozent! > 0) Then
                GesamtDauer! = (Dauer! / Prozent!) * 100!
            Else
                GesamtDauer! = Dauer!
            End If
            RestDauer! = GesamtDauer! - Dauer!
            frmFortschritt3!lblBestVorsDauerWert(1).Caption = Format$(RestDauer! \ 60, "##0") + ":" + Format$(RestDauer! Mod 60, "00")
            frmFortschritt3!prgBestVors.Value = i
            frmFortschritt3!lblBestVorsProzent.Caption = Format$(Prozent!, "##0") + " %"
            
            h$ = Format$(Prozent!, "##0") + " %"
            With frmFortschritt3!picBestVorsProgress
                .Cls
                .CurrentX = (.ScaleWidth - .TextWidth(h$)) \ 2
                .CurrentY = (.ScaleHeight - .TextHeight(h$)) \ 2
                frmFortschritt3!picBestVorsProgress.Print h$
                frmFortschritt3!picBestVorsProgress.Line (0, 0)-((Prozent! * .ScaleWidth) \ 100, .ScaleHeight), vbHighlight, BF
    '                Call BitBlt(.hdc, 0, 0, .ScaleWidth, .ScaleHeight, .hdc, 0, 0, &HCC0020)
            End With
            
            DoEvents
            If (FortschrittAbbruch% = True) Then
                Exit Do
            End If
        End If
        
        KundenRec.MoveNext
    Loop
    
    h$ = Format(VIPanzahl(0), "     0") + vbTab + "berücksichtigte Kunden" + vbCrLf
    h$ = h$ + Format(VIPanzahl(1), "     0") + vbTab + "betroffene AKTIVE Kunden" + vbCrLf + vbCrLf
    For j% = 0 To 3
        h$ = h$ + Format(VIPanzahl(j% + 2), "     0") + vbTab + "Kunden mit " + Str(j%) + " Stern(en)" + vbCrLf
'        h$ = h$ + Format(VIPanzahl(j% + 2), "     0") + vbTab + "Kunden mit "
'        For i = 0 To (j - 1)
'            h$ = h$ + "*"
'        Next i
'        h$ = h$ + vbTab + "Sternen" + vbCrLf
    Next j%
    Call MessageBox(h$, vbOKOnly Or vbInformation, "Ermittlung des VIP-Status")
End If

Call DefErrPop
End Sub

Sub CalcKundenUmsätze(lKuNr&)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("CalcKundenUmsätze")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
If (Err.Number = 94) Then
    Resume Next
Else
    Select Case DefErrAnswer(Err.Source, Err.Number, Err.Description, DefErrModul)
    Case vbRetry
      Resume
    Case vbIgnore
      Resume Next
    End Select
    End
End If
DefErrEnd:
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Dim i%, j%, iDatum%, DatumOk%, multi%, Art%, geb%, VIPklasse%, AktMon%, AnzBesuche%, AnzBarBesuche%, iMw%, iMwSt%
Dim Preis#, NettoVk#, Spanne#, Ertrag#, dVal#
Dim h$, h2$, pzn$, LastDat$, AktDat$
Dim VipDat As Date

lstSortierung.Clear

'If (lKuNr = 298) Then
'    Beep
'End If

For j% = 0 To 1
    SumUmsatz#(j%) = 0
    SumErtrag#(j%) = 0
    For i% = 0 To 4
        ArtUmsatz#(j%, i%) = 0
        ArtErtrag#(j%, i%) = 0
    Next i%
Next j%

For j% = 0 To UBound(MonatsErträge)
    With MonatsErträge(j%)
        .Ertrag = 0
        .AnzBesuche = 0
        .AnzBarBesuche = 0
    End With
Next j%

Set KunBezugRec = KunBezugDB.OpenRecordset("Bezug", dbOpenTable)
KunBezugRec.index = "KundenNr"
KunBezugRec.Seek ">=", lKuNr

If (KunBezugRec.NoMatch = False) Then
    LastDat$ = ""
    AktMon = 0
    Do
        If (KunBezugRec.EOF) Then
            Exit Do
        End If
        
        If (KunBezugRec!KundenNr <> lKuNr) Then
            Exit Do
        End If
        
        AktDat = Format(KunBezugRec!DATUM, "DDMMYYHHNN")
        If (AktDat <> LastDat) Then
            AktMon = DateDiff("m", KunBezugRec!DATUM, Now) + 1
            ' Pflaster gegen F9 bei länger zurückliegenden Bezugsdaten
            If (AktMon < 0) Or (AktMon > 180) Then
                AktMon = 180
            End If
            MonatsErträge(AktMon).AnzBesuche = MonatsErträge(AktMon).AnzBesuche + 1
        End If
        
        iDatum% = iDate(Format(KunBezugRec!DATUM, "DDMMYY"))
        If (iDatum% >= JahresGrenzen%(0, 0)) And (iDatum% <= JahresGrenzen%(0, 1)) Then
            DatumOk% = 1
        ElseIf (iDatum% >= JahresGrenzen%(1, 0)) And (iDatum% <= JahresGrenzen%(1, 1)) Then
            DatumOk% = 2
        Else
            DatumOk% = 0
        End If
        
        multi% = KunBezugRec!anzahl
        If (multi% = 0) Then
            multi% = 1
        End If
        
        Preis# = KunBezugRec!Preis * multi%
        If (Preis# <> 0) Then
            geb% = 0
    '        If (kundBezug.ZuzaFlag <> 1) Then
                h2$ = KunBezugRec!Text
                If (Val(KunBezugRec!RezeptNr) > 0) Then
                    If (para.Land <> "D") Or (KunBezugRec!Zuzahlung <> 0) Then
                        geb% = 1
                    End If
                ElseIf (Left$(h2$, 10) = "AUFZAHLUNG") Or (Left$(h2$, 10) = "MEHRKOSTEN") Then
                    geb% = 2
                ElseIf (Left$(h2$, 15) = "OFFENE GEBÜHREN") Then
                    geb% = 3
                ElseIf (Left$(h2$, 1) = "<") Then   'Art. aus Rp gefallen - wird derzeit
                    geb% = 4               'nur in D gekennzeichnet
                End If
    '        End If
            
            Art% = 1
            If (Val(KunBezugRec!RezeptNr) <> 0) Then
                Art% = 3
            Else
                If (geb% = 3) Or (geb% = 4) Or (geb% = 5) Then
                    Art% = 3
                End If
                If (geb% = 2) Then
                    Art% = 4
                End If
                If (KunBezugRec!RezeptArt = 5) Or (KunBezugRec!PrivRezNr <> 0) Then
                    Art% = 2
                End If
            End If
            
            If (KunBezugRec!Rabattfähig) And (para.Land = "A") And (Val(KunBezugRec!RezeptNr) <> 0) Then
                Art% = 1
            End If
            
            If (para.Land = "A") And (Art% = 4) Then
                'Rabattfähige Österreich bereits weiter oben auf ArtSumme(4) gebucht
            Else
                If (DatumOk% > 0) Then
                    ArtUmsatz#(DatumOk - 1, Art%) = ArtUmsatz#(DatumOk - 1, Art%) + Preis#
                End If
            
                If (Art% = 1) Or (Art% = 2) Or (Art% = 3) Then
                    If (para.Land = "D") Then
                        pzn$ = PznString(KunBezugRec!pzn)
                        If (Trim(pzn$) <> "") Then
                            If (ArtikelDbOk) Then
                                SqlStr$ = "SELECT * FROM ARTIKEL WHERE PZN = " + pzn
                                SqlStr = SqlStr + " AND LagerKz<>0"
                                FabsErrf = Artikel.OpenRecordset(ArtikelAdoRec, SqlStr)
                            Else
                                FabsErrf% = ast.IndexSearch(0, pzn$, FabsRecno&)
                                If (FabsErrf% = 0) Then
                                    ast.GetRecord (FabsRecno& + 1)
                                End If
                            End If
                            If (FabsErrf% = 0) Then
                            Else
                                SqlStr$ = "SELECT * FROM TAXE WHERE PZN = " + SqlPzn(pzn$)
                                'Set TaxeRec = TaxeDB.OpenRecordset(SQLStr$)
                                On Error Resume Next
                                TaxeRec.Close
                                Err.Clear
                                On Error GoTo DefErr
                                TaxeRec.Open SqlStr, taxeAdoDB.ActiveConn
                                If (TaxeRec.EOF = False) Then
                                    FabsErrf = 0
                                    Call Taxe2ast(pzn$)
                                End If
                            End If
                            If (FabsErrf% = 0) Then
                                If (ast.aep > 0) And (ast.avp > 0) Then
                                    iMw = Val(ast.mw)
                                    iMwSt = 0
                                    If (iMw >= 0) And (iMw < 10) Then
                                        iMwSt = para.mwst(iMw)
                                    End If
                                    NettoVk# = ast.avp / (100# + iMwSt) * 100#
'                                    NettoVk# = ast.avp / (100# + para.Mwst(Val(ast.mw))) * 100#
                                    Spanne# = NettoVk# - ast.aep
                                    
                                    If (Art% = 3) Then
                                        If (Left$(ast.Rez, 1) = "+") Then   'rezPflichtig
                                            If (iDatum >= Dat010407) Then
                                                Ertrag# = (Spanne# - 2.3)
                                            Else
                                                Ertrag# = (Spanne# - 2)
                                            End If
                                            If (Ertrag# < 0) Then
                                                Ertrag# = 0
                                            End If
                                        Else
                                            Ertrag# = Spanne# * 0.95
                                        End If
                                    Else
                                        Ertrag# = Spanne#
                                    End If
                                    
                                    h$ = sDate(iDatum)
                                    h$ = Right$(h$, 2) + Mid$(h$, 3, 2) + Left$(h$, 2) + Format(Ertrag# * 100, "0")
                                    lstSortierung.AddItem h$
                                    
                                    If (Art = 1) Then
                                        MonatsErträge(AktMon).Ertrag = MonatsErträge(AktMon).Ertrag + Ertrag * multi%
                                        If (AktDat <> LastDat) Then
                                            MonatsErträge(AktMon).AnzBarBesuche = MonatsErträge(AktMon).AnzBarBesuche + 1
                                        End If
                                    End If
                                    
                                    If (DatumOk% > 0) Then
                                        ArtErtrag#(DatumOk% - 1, Art%) = ArtErtrag#(DatumOk% - 1, Art%) + Ertrag# * multi%
                                    End If
                                End If
                            End If
                        End If
                    End If
                End If
            End If
            If (DatumOk% > 0) Then
                SumUmsatz#(DatumOk% - 1) = SumUmsatz#(DatumOk% - 1) + Preis#
            End If
        End If
        
        If (AktDat <> LastDat) Then
            LastDat = AktDat
        End If
        
        KunBezugRec.MoveNext
    Loop
End If

VIPklasse% = 0
If (VIPklassen(0).Spanne > 0) Then
    For i% = 0 To 2
        With VIPklassen(i%)
            VIPumsatz = .Umsatz
            VIPspanne = .Spanne
        End With
        If (VIPspanne <= 0) Then
            Exit For
        End If
        
'        VipDat = DateAdd("m", -VIPspanne, Now)
'        h$ = Format(VipDat, "YYMMDD")
'
'        dVal# = 0
'        With lstSortierung
'            For j% = 1 To .ListCount
'                If (Left$(.List(j% - 1), 6) >= h$) Then
'                    dVal# = dVal# + xVal(Mid$(.List(j% - 1), 7))
'                End If
'            Next j%
'        End With
        dVal# = 0
        AnzBesuche = 0
        AnzBarBesuche = 0
        For j% = 1 To VIPspanne
            dVal = dVal + MonatsErträge(j%).Ertrag
            AnzBesuche = AnzBesuche + MonatsErträge(j%).AnzBesuche
            AnzBarBesuche = AnzBarBesuche + MonatsErträge(j%).AnzBarBesuche
        Next j%
        If (dVal > 0) Then
            dVal = dVal * AnzBarBesuche / AnzBesuche
    
            If (dVal >= VIPumsatz) Then
                VIPklasse% = i% + 1
            End If
        End If
    Next i%
End If

h$ = Trim(CheckNullStr(KundenRec!Anrede))
h$ = Trim(h$ + " " + Trim(CheckNullStr(KundenRec!Titel)))
h$ = Trim(h$ + Trim(CheckNullStr(KundenRec!Vorname)))
h$ = Trim(h$ + " " + Trim(CheckNullStr(KundenRec!Name)))
If (h$ <> "") Then
    VIPanzahl(0) = VIPanzahl(0) + 1
    If (CheckNullLong(KundenRec!Status) = 0) Then
        VIPanzahl(1) = VIPanzahl(1) + 1
        VIPanzahl(2 + VIPklasse) = VIPanzahl(2 + VIPklasse) + 1
    End If
End If


KundenRec.Edit
KundenRec!VIPkunde = VIPklasse%
For j% = 0 To 1
    For i% = 1 To 3
        KundenRec.Fields("Umsatz" + CStr(j%) + CStr(i%)) = ArtUmsatz#(j%, i%)
        KundenRec.Fields("Ertrag" + CStr(j%) + CStr(i%)) = ArtErtrag#(j%, i%)
    Next i%
Next j%
KundenRec.Update
            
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

h$ = "1000"
l& = GetPrivateProfileString("ArtikelStamm", "MaxArtikelListeSize", "1000", h$, 5, CurDir + "\winop.ini")
MaxArtikelListeSize% = Val(Left$(h$, l&))
    
Call DefErrPop
End Sub

Sub ShowToolbar()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("ShowToolbar")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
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


