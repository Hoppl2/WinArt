VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "msflxgrd.ocx"
Object = "{6B7E6392-850A-101B-AFC0-4210102A8DA7}#1.3#0"; "COMCTL32.OCX"
Object = "{FE0065C0-1B7B-11CF-9D53-00AA003C9CB6}#1.1#0"; "COMCT232.OCX"
Object = "{65ED66DD-4DAA-499D-95C5-98B8A92C2A2B}#63.0#0"; "nlbutton.ocx"
Begin VB.Form frmNeueRabattArtikel 
   Caption         =   "Neue NICHT-lagernde Rabattartikel"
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
   Icon            =   "NeueRabattArtikel.frx":0000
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
      TabIndex        =   20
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
      TabIndex        =   19
      TabStop         =   0   'False
      Top             =   2400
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
      Begin VB.CommandButton cmdListe 
         Caption         =   "Liste aktualisieren (F7)"
         Default         =   -1  'True
         Height          =   450
         Left            =   3000
         TabIndex        =   23
         Top             =   120
         Width           =   1200
      End
      Begin VB.ComboBox cboAuswahl 
         Height          =   360
         Index           =   0
         Left            =   720
         Sorted          =   -1  'True
         Style           =   2  'Dropdown-Liste
         TabIndex        =   22
         Top             =   0
         Width           =   975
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
      Begin nlCommandButton.nlCommand nlcmdListe 
         Height          =   375
         Left            =   1800
         TabIndex        =   24
         Top             =   0
         Visible         =   0   'False
         Width           =   975
         _ExtentX        =   1720
         _ExtentY        =   661
         Caption         =   "nlCommand"
      End
      Begin VB.Label lblAuswahl 
         Caption         =   "&Krankenkasse:"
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
         TabIndex        =   21
         Top             =   0
         Width           =   615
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
         TabIndex        =   17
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
            Picture         =   "NeueRabattArtikel.frx":0442
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "NeueRabattArtikel.frx":06D4
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "NeueRabattArtikel.frx":09EE
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "NeueRabattArtikel.frx":0B00
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "NeueRabattArtikel.frx":0D92
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "NeueRabattArtikel.frx":1024
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "NeueRabattArtikel.frx":133E
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "NeueRabattArtikel.frx":1658
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "NeueRabattArtikel.frx":1972
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "NeueRabattArtikel.frx":1C04
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "NeueRabattArtikel.frx":1E96
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "NeueRabattArtikel.frx":21B0
            Key             =   ""
         EndProperty
         BeginProperty ListImage13 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "NeueRabattArtikel.frx":24CA
            Key             =   ""
         EndProperty
         BeginProperty ListImage14 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "NeueRabattArtikel.frx":275C
            Key             =   ""
         EndProperty
         BeginProperty ListImage15 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "NeueRabattArtikel.frx":2A76
            Key             =   ""
         EndProperty
         BeginProperty ListImage16 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "NeueRabattArtikel.frx":2D08
            Key             =   ""
         EndProperty
         BeginProperty ListImage17 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "NeueRabattArtikel.frx":2F9A
            Key             =   ""
         EndProperty
         BeginProperty ListImage18 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "NeueRabattArtikel.frx":32B4
            Key             =   ""
         EndProperty
         BeginProperty ListImage19 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "NeueRabattArtikel.frx":3546
            Key             =   ""
         EndProperty
         BeginProperty ListImage20 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "NeueRabattArtikel.frx":37D8
            Key             =   ""
         EndProperty
         BeginProperty ListImage21 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "NeueRabattArtikel.frx":3A6A
            Key             =   ""
         EndProperty
         BeginProperty ListImage22 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "NeueRabattArtikel.frx":3D84
            Key             =   ""
         EndProperty
         BeginProperty ListImage23 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "NeueRabattArtikel.frx":409E
            Key             =   ""
         EndProperty
         BeginProperty ListImage24 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "NeueRabattArtikel.frx":43B8
            Key             =   ""
         EndProperty
         BeginProperty ListImage25 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "NeueRabattArtikel.frx":46D2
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
            Picture         =   "NeueRabattArtikel.frx":49EC
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "NeueRabattArtikel.frx":4AFE
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "NeueRabattArtikel.frx":4D90
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "NeueRabattArtikel.frx":4EA2
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "NeueRabattArtikel.frx":5134
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "NeueRabattArtikel.frx":53C6
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "NeueRabattArtikel.frx":5658
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "NeueRabattArtikel.frx":5972
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "NeueRabattArtikel.frx":5C8C
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "NeueRabattArtikel.frx":5F1E
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "NeueRabattArtikel.frx":61B0
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "NeueRabattArtikel.frx":64CA
            Key             =   ""
         EndProperty
         BeginProperty ListImage13 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "NeueRabattArtikel.frx":67E4
            Key             =   ""
         EndProperty
         BeginProperty ListImage14 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "NeueRabattArtikel.frx":6A76
            Key             =   ""
         EndProperty
         BeginProperty ListImage15 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "NeueRabattArtikel.frx":6D90
            Key             =   ""
         EndProperty
         BeginProperty ListImage16 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "NeueRabattArtikel.frx":7022
            Key             =   ""
         EndProperty
         BeginProperty ListImage17 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "NeueRabattArtikel.frx":72B4
            Key             =   ""
         EndProperty
         BeginProperty ListImage18 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "NeueRabattArtikel.frx":75CE
            Key             =   ""
         EndProperty
         BeginProperty ListImage19 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "NeueRabattArtikel.frx":76E0
            Key             =   ""
         EndProperty
         BeginProperty ListImage20 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "NeueRabattArtikel.frx":77F2
            Key             =   ""
         EndProperty
         BeginProperty ListImage21 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "NeueRabattArtikel.frx":7904
            Key             =   ""
         EndProperty
         BeginProperty ListImage22 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "NeueRabattArtikel.frx":7C1E
            Key             =   ""
         EndProperty
         BeginProperty ListImage23 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "NeueRabattArtikel.frx":7F38
            Key             =   ""
         EndProperty
         BeginProperty ListImage24 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "NeueRabattArtikel.frx":8252
            Key             =   ""
         EndProperty
         BeginProperty ListImage25 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "NeueRabattArtikel.frx":856C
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
         Caption         =   ""
         Index           =   3
         Shortcut        =   {F5}
      End
      Begin VB.Menu mnuBearbeitenInd 
         Caption         =   "&Drucken"
         Index           =   4
         Shortcut        =   {F6}
      End
      Begin VB.Menu mnuBearbeitenInd 
         Caption         =   "&Krankenkasse einlesen"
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
         Caption         =   "Auf &Lager nehmen"
         Index           =   13
         Shortcut        =   +{F6}
      End
      Begin VB.Menu mnuBearbeitenInd 
         Caption         =   ""
         Index           =   14
         Shortcut        =   +{F7}
      End
      Begin VB.Menu mnuBearbeitenInd 
         Caption         =   "&Aut Idem"
         Index           =   15
         Shortcut        =   +{F8}
      End
      Begin VB.Menu mnuBearbeitenInd 
         Caption         =   ""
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
Attribute VB_Name = "frmNeueRabattArtikel"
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

Dim AnzAnzeige%
Dim MaxAnzeige%

Dim AnzLblAnzahl%

Dim ErstOk%

Dim SqlTaxeSuch$

Dim SortCol%
Dim SortModus%

Dim SortCols%(5)
Dim AnzSortCols%
Dim SortTypen$

Private Const DefErrModul = "NEUERABATTARTIKEL.FRM"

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

'Call opBereich.WechselModus(NeuerModus)
'txtMatchcode.Enabled = (NeuerModus = 0)
'
'opToolbar.ShowToolbar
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

If (ActiveControl.Name = cboAuswahl(0).Name) Then
    Unload Me
Else
    cboAuswahl(0).SetFocus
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

On Error Resume Next
If (index = 0) Then
'    txtFlexBack.SetFocus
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
Dim ind%

If (ActiveControl.Name = cboAuswahl(0).Name) And (KeyAscii = 13) Then
    If (para.Newline) Then
        nlcmdListe.SetFocus
    Else
        cmdListe.SetFocus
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

ProgrammModus% = 0

With flxarbeit(0)
    .Cols = 11
    .Rows = 2
    .FixedRows = 1
    .FormatString = "^" + Chr(214) + "|<PZN|<Wirkstoff ... Menge|<PZN|<Name|>Menge|^Meh|^NGr|||"
    
    SortTypen = "3101000" + String(20, "0")
    
    .SelectionMode = flexSelectionByRow
    .HighLight = flexHighlightWithFocus
End With
Call cboAuswahlBefüllen(0)
        
'mnuBearbeitenInd(MENU_F3).Enabled = True    'False
'mnuBearbeitenInd(MENU_F4).Enabled = False
'mnuBearbeitenInd(MENU_F7).Enabled = False
'mnuBearbeitenInd(MENU_F9).Enabled = False
'mnuBearbeitenInd(MENU_SF3).Enabled = True
'mnuBearbeitenInd(MENU_SF4).Enabled = True
''mnuBearbeitenInd(MENU_SF6).Enabled = False
'mnuBearbeitenInd(MENU_SF7).Enabled = False
'mnuBearbeitenInd(MENU_SF8).Enabled = False
'For i% = 0 To 7
'    cmdToolbar(i% + 1).Enabled = mnuBearbeitenInd(i%).Enabled
'Next i%
'For i% = 8 To 15
'    cmdToolbar(i% + 1).Enabled = mnuBearbeitenInd(i% + 1).Enabled
'Next i%

If (para.Newline) Then
    mnuToolbar.Visible = False
    mnuNlToolbar.Visible = True
    mnuNlToolbarInd(opToolbar.Size).Checked = True
End If


'Call WechselModus(1)
'Call WechselModus(0)

Call InitAnimation

HochfahrenAktiv% = False
picBack(0).Visible = True

ErstOk% = True

Call WheelHook(Me.hWnd)

Call DefErrPop
End Sub

Private Sub Form_Unload(Cancel As Integer)
Call WheelUnHook(Me.hWnd)
End Sub

Private Sub cboAuswahlBefüllen(index%)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("cboAuswahlBefüllen")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
Select Case DefErrAnswer(Err.Source, Err.Number, Err.Description, DefErrModul)
Case vbRetry
  Resume
Case vbIgnore
  Resume Next
End Select
End
DefErrEnd:
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Dim i%, j%, ab%, iNr%, iListenNr%
Dim l&
Dim h$, ListenName$, sIniDatei$, sSection$
Dim RezSpeicherDB As Database
Dim AutIdemKkRec As Recordset

Set RezSpeicherDB = OpenDatabase("rezepte.mdb", False, True)
With cboAuswahl(index)
    .Clear

    SQLStr$ = "SELECT TOP 50 * FROM AutIdemKrankenkassen ORDER BY AnzRezepte DESC"
    Set AutIdemKkRec = RezSpeicherDB.OpenRecordset(SQLStr$)
    Do
        If (AutIdemKkRec.EOF) Then
            Exit Do
        End If
    
        h$ = Trim(AutIdemKkRec!Name) + Space(100) + CStr(AutIdemKkRec!ik)
        .AddItem h$
    
        AutIdemKkRec.MoveNext
    Loop
    
    If (.ListCount < 1) Then
        .AddItem "(leer)"
    End If
    
    .ListIndex = 0
End With
RezSpeicherDB.Close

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
    txt$ = Trim(.TextMatrix(.row, 4)) + "  " + Trim(.TextMatrix(.row, 5)) + .TextMatrix(.row, 6)
End With

Select Case index

    Case MENU_F2
'        If (ProgrammModus% = 1) Then
'            If (ActiveControl.Name = flxInfo(0).Name) Then
'                Call InfoMain.InsertInfoBelegung(flxInfo(0).row)
'                opBereich.InfoAnzZeilen = InfoMain.AnzInfoZeilen
'                Call opBereich.RefreshBereich
'                Call ZeigeInfo
'            End If
'        Else
'            With flxarbeit(0)
'                StammdatenPzn$ = .TextMatrix(.row, 1)
'            End With
'            Unload Me
'        End If
    
    Case MENU_F3
'        MerkzettelModus = (MerkzettelModus + 1) Mod 2
'
'        mnuBearbeitenInd(MENU_F3).Enabled = True
'        mnuBearbeitenInd(MENU_F4).Enabled = False
'        mnuBearbeitenInd(MENU_F5).Enabled = (MerkzettelModus = 0)
'        mnuBearbeitenInd(MENU_F7).Enabled = False
'        mnuBearbeitenInd(MENU_SF3).Enabled = (MerkzettelModus = 0)
'        mnuBearbeitenInd(MENU_SF4).Enabled = (MerkzettelModus = 0)
'        mnuBearbeitenInd(MENU_SF6).Enabled = (MerkzettelModus = 0)
'        mnuBearbeitenInd(MENU_SF7).Enabled = False
'        mnuBearbeitenInd(MENU_SF8).Enabled = False
'        For i% = 0 To 7
'            cmdToolbar(i% + 1).Enabled = mnuBearbeitenInd(i%).Enabled
'        Next i%
'        For i% = 8 To 15
'            cmdToolbar(i% + 1).Enabled = mnuBearbeitenInd(i% + 1).Enabled
'        Next i%
'
'
'        h$ = RTrim(UCase(txtMatchcode.text))
'        If (Left$(h$, 1) = "#") Then h$ = Mid$(h$, 2)
'        erg% = SuchArtikel%(h$, opBereich.ArbeitAnzZeilen)
    
    Case MENU_F5
'        If (ProgrammModus% = 1) Then
'            If (ActiveControl.Name = flxInfo(0).Name) Then
'                Call InfoMain.LoescheInfoBelegung(flxInfo(0).row, (flxInfo(0).col - 1) \ 2)
'                opBereich.InfoAnzZeilen = InfoMain.AnzInfoZeilen
'                Call opBereich.RefreshBereich
'                Call ZeigeInfo
'            End If
'        Else
'            Call LoescheMerkzettelZeile
'            Call NaechsteMerkzettelZeile
'        End If
        
    Case MENU_F6
        Call DruckeArtikelListe
'        frmDruckParam.Show 1
    
    Case MENU_F7
        nlcmdListe.Value = True
        
    Case MENU_F8
        If (ProgrammModus% = 1) Then
'            If (ActiveControl.Name = flxInfo(0).Name) Then
'                col% = flxInfo(0).col
'                If (col% > 0) And (col% Mod 2) Then
'                    row% = flxInfo(0).row
'                    If (InfoMain.Bezeichnung(row%, (col% - 1) \ 2) <> "") Then
'                        Call EditInfoName
'                    End If
'                End If
'            End If
        Else
            Call ZusatzFenster(ZUSATZ_ARTIKEL, pzn$, txt$)
        End If
    
    Case MENU_SF2
        Call AnzeigeFenster(TEXT_BESTELLSTATUS, pzn$, txt$)
    
    Case MENU_SF3
        Call AuswahlSetzen
        
    Case MENU_SF4
        Call AuswahlSetzen(False)
    
    Case MENU_SF5
        Call ZeigeStatistik(StammdatenPzn$)
        
    Case MENU_SF6
        Call AbschlussArtikelListe
    
    Case MENU_SF7
    
    Case MENU_SF8
        txt$ = "!" + pzn
        mErg$ = Matchcode(6, pzn$, txt$, True, True, True)
'        If (mErg$ <> "") Then
'            If (CheckÄnderung% = 0) Then
'                Call DefErrPop: Exit Sub
'            End If
'            StammdatenPzn$ = pzn$
'            Call StammdatenBefuellen
'        End If
        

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

'If (ProgrammModus% = 0) Then
'    Call WechselModus(1)
'Else
'    Call WechselModus(0)
'End If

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

'LoeschModus% = index
'Call LoescheMerkzettel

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
Dim c As Control

If (picToolTip.Visible = True) Then
    picToolTip.Visible = False
End If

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

With cboAuswahl(0)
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
Dim row%, col%, erg%
Dim h$

If (ProgrammModus% = 1) Then
'    If (ActiveControl.Name = flxarbeit(0).Name) Then
'    ElseIf (ActiveControl.Name = flxInfo(0).Name) Then
'        With flxInfo(0)
'            row% = .row
'            col% = .col
'            h$ = RTrim(.text)
'        End With
'        If (col% Mod 2) Then
'            If (ProgrammTyp% = 0) Then
'                Call InfoMain.EditInfoBelegung
'            Else
'                Call InfoMain.EditInfoBelegung(3)
'            End If
'            Call ZeigeInfo
'        End If
'    End If
ElseIf (ActiveControl.Name = flxarbeit(0).Name) Then
'    Call ToggleAuswahlZeile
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

'Sub ZeigeInfoBereichAdd(sLifDat$, index%)
''DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
'Call DefErrFnc("ZeigeInfoBereichAdd")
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
'Dim j%, Lief%
'Dim h$, h2$, h3$
'
'Call DefErrPop
'End Sub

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
        
'erg% = SuchArtikel%(UCase(SearchLetter$), opBereich.ArbeitAnzZeilen)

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
    
    .ColWidth(0) = TextWidth(String(1, "X"))
    .ColWidth(1) = 0    'TextWidth(String(8, "9"))
    .ColWidth(2) = 0
    .ColWidth(3) = TextWidth(String(8, "9"))
    .ColWidth(4) = TextWidth(String(50, "X"))
    .ColWidth(5) = TextWidth(String(6, "9"))
    .ColWidth(6) = TextWidth(String(3, "X"))
    .ColWidth(7) = TextWidth(String(3, "X"))
    .ColWidth(8) = 0
    .ColWidth(9) = 0
    .ColWidth(.Cols - 1) = wpara.FrmScrollHeight
    
    spBreite% = 0
    For i% = 0 To (.Cols - 1)
        If (.ColWidth(i%) > 0) And (i% < (.Cols - 1)) Then
            .ColWidth(i%) = .ColWidth(i%) + TextWidth("XX")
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
Dim i%, spBreite%, yDiff%
Dim X&

On Error Resume Next

Font.Size = wpara.FontSize(0) + 4
X = wpara.LinksX
For i = 0 To 0
    With lblAuswahl(i)
        .FontSize = Me.FontSize
    '    .FontBold = True
        .Width = Me.TextWidth(.Caption) + 30
        .Height = Me.TextHeight(.Caption) '* 2
        .Alignment = 2
        .BorderStyle = 0
        
        .Left = X
        .Top = wpara.TitelY
    End With
    With cboAuswahl(i)
        .FontSize = Me.FontSize
        .Width = Me.TextWidth(String(40, "X"))
        
        yDiff% = (.Height - lblAuswahl(i).Height) / Screen.TwipsPerPixelY
        yDiff% = (yDiff% \ 2) * Screen.TwipsPerPixelY
    
        .Left = lblAuswahl(i).Left + lblAuswahl(i).Width + 300
        .Top = lblAuswahl(i).Top - yDiff%
        
        X = .Left + .Width + 900
    End With
Next i
Font.Size = wpara.FontSize(0)

With cmdListe
    .Width = TextWidth(.Caption) + 150
    .Height = wpara.ButtonY - 90
    .Top = lblAuswahl(0).Top - (.Height - lblAuswahl(0).Height) / 2
'    .Left = fmeArtPflegePara.Left
    .Left = X
End With
If (para.Newline) Then
    With nlcmdListe
        .Init
        .Height = cboAuswahl(0).Height + 90
        .Left = cmdListe.Left
        .Top = lblAuswahl(0).Top - (.Height - lblAuswahl(0).Height) / 2
        .TabIndex = cmdListe.TabIndex
        .Enabled = cmdListe.Enabled
        .Visible = True
        .Caption = cmdListe.Caption
        .AutoSize = True
    End With
    cmdListe.Visible = False
End If

With lblAnzahlWert(0)
    .Left = Me.ScaleWidth - wpara.LinksX - .Width
    .Top = lblAuswahl(0).Top - 45
    .Caption = Space(10)
End With
For i% = 1 To (AnzLblAnzahl% - 1)
    With lblAnzahlWert(i%)
        .Left = lblAnzahlWert(i% - 1).Left
        .Top = lblAnzahlWert(i% - 1).Top + lblAnzahlWert(i% - 1).Height
    End With
Next i%

With lblAnzahl(0)
    .Left = lblAnzahlWert(0).Left - .Width - 150
    .Top = lblAuswahl(0).Top - 45
End With
For i% = 1 To (AnzLblAnzahl% - 1)
    With lblAnzahl(i%)
        .Left = lblAnzahl(i% - 1).Left
        .Top = lblAnzahl(i% - 1).Top + lblAnzahl(i% - 1).Height
    End With
Next i%

If (para.Newline) Then
    With cboAuswahl(0)
        .BackColor = vbWhite
        If (.Appearance = 1) Then
            Call wpara.ControlBorderless(cboAuswahl(0), 2, 2)
        Else
            Call wpara.ControlBorderless(cboAuswahl(0), 1, 1)
        End If
    End With
    With picBack(0)
        .ForeColor = RGB(180, 180, 180) ' vbWhite
        .FillStyle = vbSolid
        .FillColor = vbWhite
        RoundRect .hdc, (cboAuswahl(0).Left - 60) / Screen.TwipsPerPixelX, (cboAuswahl(0).Top - 30) / Screen.TwipsPerPixelY, (cboAuswahl(0).Left + cboAuswahl(0).Width + 60) / Screen.TwipsPerPixelX, (cboAuswahl(0).Top + cboAuswahl(0).Height + 15) / Screen.TwipsPerPixelY, 10, 10
    End With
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
'cboAuswahl(0).BackColor = wpara.FarbeArbeit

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

'EditModus% = 1
'
'EditRow% = flxInfo(0).row
'EditCol% = flxInfo(0).col
'
'Load frmEdit
'
'With frmEdit
'    .Left = picBack(0).Left + flxInfo(0).Left + flxInfo(0).ColPos(EditCol%) + 45
'    .Left = .Left + Me.Left + wpara.FrmBorderHeight
'    .Top = picBack(0).Top + flxInfo(0).Top + EditRow% * flxInfo(0).RowHeight(0)
'    .Top = .Top + Me.Top + wpara.FrmBorderHeight + wpara.FrmCaptionHeight + wpara.FrmMenuHeight
'    .Width = flxInfo(0).ColWidth(EditCol%)
'    .Height = frmEdit.txtEdit.Height 'flxarbeit(0).RowHeight(1)
'End With
'With frmEdit.txtEdit
'    .Width = frmEdit.ScaleWidth
'    .Left = 0
'    .Top = 0
'    h2$ = InfoMain.Bezeichnung(EditRow%, (EditCol% - 1) \ 2)
'    .text = h2$
'    .BackColor = vbWhite
'    .Visible = True
'End With
'
'frmEdit.Show 1
'
'If (EditErg%) Then
'    If (Trim$(EditTxt$) <> "") Then
'        InfoMain.Bezeichnung(EditRow%, (EditCol% - 1) \ 2) = EditTxt$
'        Call ZeigeInfo
'    End If
'End If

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

Private Sub flxArbeit_MouseUp(index As Integer, Button As Integer, Shift As Integer, X As Single, y As Single)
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
Dim h$, Key$
Dim iDat As Date

If (ProgrammModus = 1) Then
    Call DefErrPop: Exit Sub
End If

OrgSortCol% = SortCol%
SortNeu% = True
With flxarbeit(0)
    KeyCol% = .Cols - 2
    
    row% = .row
    
    If (.Rows <= 2) Then
        Call DefErrPop: Exit Sub
    End If
    
    If (y <= .RowHeight(0)) Then
        col% = .Cols - 1
        For i% = 1 To (.Cols - 1)
            If (X < .ColPos(i%)) Then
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
            .text = ""
        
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
                iSortModus% = Mid(SortTypen, col% + 1, 1)
                h$ = .TextMatrix(i%, col%)
                
                Select Case iSortModus%
                
                    Case 0
                        Key$ = h$
                    Case 1
'                        dKey# = xVal(h$)
'                        If (dKey# >= 0) Then
'                            key$ = Format(dKey#, "+000000.00")
'                        Else
'                            key$ = Format(dKey#, "000000.00")
'                        End If
                        dKey# = xVal(h$) + 100000000
'                        If (dKey# >= 0) Then
'                            key$ = Format(dKey#, "+000000.00")
'                        Else
                            Key$ = Format(dKey#, "000000000.00")
'                        End If
                    Case 2
                        If (h$ = "") Then
                            iDat = "01.01.1900"
                        Else
'                            iDat = Left$(h$, 2) + "." + Mid$(h$, 3, 2) + "." + "20" + Right$(h$, 2)
                            iDat = h$
                        End If
                        Key$ = Format(iDat, "YYYYMMDD")
                    Case 3
                        If (h$ = Chr$(214)) Then
                            Key$ = "0"
                        Else
                            Key$ = "1"
                        End If
                    
                End Select
                
                .TextMatrix(i%, KeyCol%) = .TextMatrix(i%, KeyCol%) + Key$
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
        .row = 0
        .col = 0
        .RowSel = .row
        .ColSel = .Cols - 1
        .CellBackColor = .BackColorFixed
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
Dim RkLaufNr&, lColor&
Dim h$, KalkText$, DirektWerte$
Static aRkLaufNr&, aFlexRow%

KeinRowColChange% = True
Call opBereich.HighlightZeile(NurNormalMachen)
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

'Call opToolbar.SpeicherIniToolbar
'Set opToolbar = Nothing
'Set InfoMain = Nothing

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

Private Sub cmdListe_Click()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("cmdListe_Click")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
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
Dim l&, IkNr&, lAnz&
Dim h$, h2$, sInhalt$, TaxeDatum$, sLager$
Dim AutIdemRec2 As New ADODB.Recordset
Dim AutIdemRec3 As New ADODB.Recordset
Dim AutIdemRec4 As New ADODB.Recordset

h$ = Space$(50)
l& = GetPrivateProfileString("LetzteAktionen", "AktiveTaxe", h$, h$, 51, "z:\user\SysManag.ini")
TaxeDatum = Trim$(Left$(h$, l&))
If (TaxeDatum <> "") Then
    TaxeDatum = "_" + TaxeDatum
End If

IkNr = 0
h = cboAuswahl(0).text
If (Len(h) > 10) Then
    IkNr = Val(Trim(Right(h, 20)))
End If
'IkNr = 980006
If (IkNr > 0) Then
    With flxarbeit(0)
        .Redraw = False
        .Rows = .FixedRows
        
        lAnz = 0
'        SQLStr = "SELECT count(*) AS iAnz FROM NeueRabattArtikel AS RabArt LEFT JOIN"
'        SQLStr = SQLStr + " Artikel.dbo.Artikel AS LAG ON RabArt.ZoNr = LAG.PZN LEFT JOIN "
'        SQLStr = SQLStr + " Taxe" + TaxeDatum + ".dbo.Taxe AS TAX ON RabArt.ZoNr=TAX.PZN"
'        SQLStr = SQLStr + " WHERE ((LAG.PZN IS NULL) OR (LAG.LagerKz <> 1))"
'        SQLStr = SQLStr + " AND RabArt.KbvNr=" + CStr(IkNr)
'        SQLStr = SQLStr + " ORDER BY Inhalt,RabArt.SortierName"
'        AutIdemRec2.Open SQLStr, AutIdemDB.ActiveConn
'        If Not (AutIdemRec2.EOF) Then
'            lAnz = CheckNullLong(AutIdemRec2!iAnz)
'        End If
'        AutIdemRec2.Close
'        lblAnzahlWert(0) = CStr(lAnz)
        
        Me.MousePointer = vbHourglass
        
        SQLStr = "SELECT RabArt.*,Tax.Name,Tax.Menge,Tax.Einheit,Tax.NGrösse FROM NeueRabattArtikel AS RabArt LEFT JOIN"
        SQLStr = SQLStr + " Artikel" + sqlop.SqlGetSuffix + ".dbo.Artikel AS LAG ON RabArt.ZoNr = LAG.PZN LEFT JOIN "
        SQLStr = SQLStr + " Taxe" + TaxeDatum + ".dbo.Taxe AS TAX ON RabArt.ZoNr=TAX.PZN"
        SQLStr = SQLStr + " WHERE ((LAG.PZN IS NULL) OR (LAG.LagerKz <> 1))"
        SQLStr = SQLStr + " AND RabArt.KbvNr=" + CStr(IkNr)
        SQLStr = SQLStr + " AND (RabArt.AltZonr IS NULL)"
        SQLStr = SQLStr + " ORDER BY Inhalt,RabArt.SortierName"
        AutIdemRec2.Open SQLStr, AutIdemDB.ActiveConn
        Do
            If (AutIdemRec2.EOF) Then
                Exit Do
            End If
            
            sInhalt = ""
            h = CheckNullStr(AutIdemRec2!Inhalt)
            Do
                ind = InStr(h, Chr(10))
                If (ind = 0) Then
                    Exit Do
                End If
                
                h2 = Left(h, ind - 1)
                h = Mid(h, ind + 1)
                
                ind = InStr(h2, vbTab)
                If (ind > 0) Then
                    SQLStr = "SELECT TOP 1* From Stoffname WHERE StoffNr = " + Left(h2, ind - 1)
                    AutIdemRec4.Open SQLStr, AutIdemDB.ActiveConn
                    If Not (AutIdemRec4.EOF) Then
                        h2 = CheckNullStr(AutIdemRec4!Name) + Space(2) + CStr(xVal(Mid(h2, ind + 1)))
                    Else
                        h2 = Left(h2, ind - 1) + Space(2) + CStr(xVal(Mid(h2, ind + 1)))
                    End If
                    AutIdemRec4.Close
                End If
                If (sInhalt <> "") Then
                    sInhalt = sInhalt + "  /  "
                End If
                sInhalt = sInhalt + h2
            Loop
            
            .AddItem ""
            .TextMatrix(.Rows - 1, 0) = ""
            .TextMatrix(.Rows - 1, 1) = PznString(AutIdemRec2!ZoNr)
            .TextMatrix(.Rows - 1, 2) = sInhalt
            .TextMatrix(.Rows - 1, 3) = PznString(AutIdemRec2!ZoNr)
            .TextMatrix(.Rows - 1, 4) = CheckNullStr(AutIdemRec2!Name)
            .TextMatrix(.Rows - 1, 5) = CheckNullStr(AutIdemRec2!menge)
            .TextMatrix(.Rows - 1, 6) = CheckNullStr(AutIdemRec2!einheit)
            .TextMatrix(.Rows - 1, 7) = CheckNullStr(AutIdemRec2!NGrösse)
            
            sLager = "0"
            If (sInhalt <> "") Then
                SQLStr = "SELECT TOP 1 RabArt.ZoNr,LAG.NAME FROM NeueRabattArtikel AS RabArt LEFT JOIN"
                SQLStr = SQLStr + " Artikel" + sqlop.SqlGetSuffix + ".dbo.Artikel AS LAG ON RabArt.ZoNr = LAG.PZN "
                SQLStr = SQLStr + " WHERE (LAG.LagerKz = 1) AND ((LAG.HALT<>'S') OR (LAG.POSLAG>0))"
                SQLStr = SQLStr + " AND RabArt.KbvNr=" + CStr(IkNr)
                SQLStr = SQLStr + " AND (RabArt.Inhalt='" + CheckNullStr(AutIdemRec2!Inhalt) + "')"
                SQLStr = SQLStr + " AND (LAG.NGrösse='" + AutIdemRec2!NGrösse + "')"
                AutIdemRec3.Open SQLStr, AutIdemDB.ActiveConn
                If Not (AutIdemRec3.EOF) Then
                    sLager = "1"
                    
                    .FillStyle = flexFillRepeat
                    .row = .Rows - 1
                    .col = 0
                    .RowSel = .row
                    .ColSel = .Cols - 1
                    .CellFontBold = True
                    .FillStyle = flexFillSingle
                Else
                    AutIdemRec3.Close
                    SQLStr$ = "SELECT * FROM PZNSUBST LEFT JOIN"
                    SQLStr = SQLStr + " Artikel" + sqlop.SqlGetSuffix + ".dbo.Artikel AS LAG ON PZNSUBST.SUBSTPZN = LAG.PZN "
                    SQLStr = SQLStr + " WHERE (LAG.LagerKz = 1) AND ((LAG.HALT<>'S') OR (LAG.POSLAG>0))"
                    SQLStr = SQLStr + " AND PZNSUBST.PZN = " + PznString(AutIdemRec2!ZoNr)
                    AutIdemRec3.Open SQLStr, AutIdemDB.ActiveConn
                    If Not (AutIdemRec3.EOF) Then
                        .row = .Rows - 1
                        .col = 7
                        .RowSel = .row
                        .ColSel = .col
                        .CellFontBold = True
                        .FillStyle = flexFillSingle
                        Beep
                    End If
                End If
                AutIdemRec3.Close
            End If
            .TextMatrix(.Rows - 1, 8) = sLager + CheckNullStr(AutIdemRec2!Inhalt) + CheckNullStr(AutIdemRec2!SortierName)
            
            lAnz = lAnz + 1
            
            AutIdemRec2.MoveNext
        Loop
        AutIdemRec2.Close
        
        If (.Rows = .FixedRows) Then
            .AddItem vbTab + vbTab + "(leer)"
        End If
        
        .row = .FixedRows
        .col = 8
        .RowSel = .Rows - 1
        .ColSel = .col
        .Sort = 5
        
        .FillStyle = flexFillRepeat
        .row = 0
        .col = 0
        .RowSel = .Rows - 1
        .ColSel = .col
        .CellFontName = "Symbol"
    '    .CellFontBold = True
    '    .CellBackColor = vbWhite
        .CellAlignment = flexAlignCenterCenter
        .FillStyle = flexFillSingle
    
        .row = .FixedRows
        .col = 0
        .ColSel = .Cols - 1
        
        .Redraw = True
        
        Me.MousePointer = vbNormal
        
        .SetFocus
        
        lblAnzahlWert(0) = CStr(lAnz)
    End With
End If

Call DefErrPop
End Sub

Private Sub nlcmdListe_Click()
Call cmdListe_Click
End Sub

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
    Next i%
    
    .Redraw = True
    .TopRow = .FixedRows
    .row = .FixedRows
    .col = 0
    .ColSel = .Cols - 1
    If (.Visible) Then
        .SetFocus
    End If
    
    Call ZeigeInfo
End With

Call DefErrPop
End Sub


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
Dim i%, j%, k%, ind%, Erst%, ErstZeile%, ze%, Hochformat%, wi%, Len9%, Anz9er%, y%, GanzeSeite%
Dim GesBreite&
Dim GesLagerwert#
Dim tx$, h$, h2$, jjmm$, Altjjmm$, sAlign$

frmDrucken.Show 1
If (DruckAuswahlErg% < 0) Then
    Call DefErrPop: Exit Function
End If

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
'BezugKopfTxt$ = AktListenName + ", " + AktAusgabeName
BezugKopfTxt$ = Trim(Left(cboAuswahl(0).text, 50))

If (DruckAuswahlErg% = 0) Then
    AnzDruckSpalten% = 0
    With flxarbeit(0)
    '    wi% = .ColWidth(2)  'PZN
    '    Len9% = wi% / 7
        For i% = 2 To (.Cols - 3)
            wi% = .ColWidth(i%)
            If (wi% > 0) Then
                Anz9er% = Int(wi% / .ColWidth(3) * 8) + 1
                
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
        .Redraw = False
        For i% = 1 To (.Rows - 1)
            If (AlleZeilen%) Or (Trim(.TextMatrix(i%, 0) <> "")) Then
                If (ErstZeile%) Then
                    Call DruckBezugKopf
                    ErstZeile% = 0
                    ze% = 0
                End If
                
                h$ = ""
                For j% = 2 To (.Cols - 2)
                    If (.ColWidth(j%) > 0) Then
                        h2$ = .TextMatrix(i%, j%)
    '                    If (j% = 1) Then
    '                        h2$ = .TextMatrix(i%, j% - 1)
    '                    End If
    '                    If (ProgrammTyp% = 0) And (ActProgram.AktAnzeige = 2) Then
    '                        If (j% >= 21) And (j% <= 28) Then
    '                            If (Trim(h2$) = "") Then
    '                                h2$ = "-"
    '                            End If
    '                        End If
    '                    End If
                        
                        h$ = h$ + h2$ + vbTab
                    End If
                Next j%
                
                .row = i
                .col = 5
                If (.CellFontBold) Then
                    Beep
                End If
                Printer.FontBold = .CellFontBold
                Call DruckZeile(h$)
                Printer.FontBold = False
                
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
        
        .row = .FixedRows
        .col = 0
        .ColSel = .Cols - 1
        .Redraw = True
    End With
        
    'Call DruckeSummenZeilen(AlleZeilen%)
    
    If (ErstZeile% = 0) Then
    '    Call DruckBezugSumme
        If (DruckAuswahlErg% = 0) Then
            Call DruckFuss(False)
            Printer.EndDoc
        End If
    End If
Else
    With flxarbeit(0)
        For i% = 0 To (.Rows - 1)
            If (AlleZeilen%) Or (Trim(.TextMatrix(i%, 0) <> "")) Then
                h$ = ""
                For j% = 2 To (.Cols - 2)
                    If (.ColWidth(j%) > 0) Then
                        h2$ = .TextMatrix(i%, j%)
                        h$ = h$ + h2$ + ";"
                    End If
                Next j%
                
                Print #EXPORT_ID, h
            End If
        Next i%
    End With
    
    Call MessageBox("Datei \user\text\" + DruckAuswahlTxt$ + " wurde erzeugt!", vbInformation)
    Close #EXPORT_ID%
End If

DruckeArtikelListe% = Not (ErstZeile%)
                
Call StopAnimation(Me)

Call DefErrPop
End Function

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
Dim i%
Dim h$

h$ = "Selektierte Artikel ausdrucken ?"
If (MessageBox(h$, vbQuestion Or vbYesNo Or vbDefaultButton1) = vbYes) Then
    Call DruckeArtikelListe(False)
End If

h$ = "Selektierte Artikel auf Lager nehmen ?"
If (MessageBox(h$, vbQuestion Or vbYesNo Or vbDefaultButton1) <> vbYes) Then
    Call DefErrPop: Exit Sub
End If

Me.MousePointer = vbHourglass
With flxarbeit(0)
    For i% = 1 To (.Rows - 1)
        If (Trim(.TextMatrix(i%, 0) <> "")) Then
            If (InLagerAufnehmen(.TextMatrix(i%, 1)) = 0) Then
                Exit For
            End If
        End If
    Next i%
End With
Me.MousePointer = vbNormal

nlcmdListe.Value = 1

Call DefErrPop
End Sub

Function InLagerAufnehmen%(pzn$)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("InLagerAufnehmen%")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
Select Case DefErrAnswer(Err.Source, Err.Number, Err.Description, DefErrModul)
Case vbRetry
  Resume
Case vbIgnore
  Resume Next
End Select
End
DefErrEnd:
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Dim AltRecno&, FabsRecno2&, FabsRecno3&
Dim h2$, vnum$, mc$, sDebug$, sKurz$, NewAlpha$, NewMatch$
Dim MatchArt As clsMatchArtikel
                        
InLagerAufnehmen% = False

SQLStr$ = "SELECT * FROM ARTIKEL WHERE PZN = " + pzn
'SQLStr = SQLStr + " AND LagerKz<>0"
FabsErrf = Artikel.OpenRecordset(ArtikelRec, SQLStr, 0)
If (FabsErrf% = 0) Then
    If (ArtikelRec!LagerKz = 0) Then
        SQLStr = "UPDATE Artikel SET"
        SQLStr = SQLStr + " LagerKz=" + CStr(1)
            
        h2 = Format(Now, "DD.MM.YYYY")
        SQLStr = SQLStr + ", AnlageDatum='" + h2 + "'"
        
        SQLStr = SQLStr + " WHERE Pzn=" + pzn$
        Call Artikel.ActiveConn.Execute(SQLStr, lRecs&, adExecuteNoRecords)
    End If
Else
    On Error Resume Next
    TaxeRec.Close
    Err.Clear
    On Error GoTo DefErr
    SQLStr$ = "SELECT * FROM TAXE WHERE PZN = " + pzn
    TaxeRec.Open SQLStr, taxeAdoDB.ActiveConn
    If (TaxeRec.EOF = False) Then
        Call Taxe2astADO(pzn)
        SQLStr = "INSERT INTO Artikel (Pzn,SortierName,Komprimiert,StdMenge,NGrösse,Zuzahlung)"
        SQLStr = SQLStr + " VALUES (" + pzn$ + "," + "'" + CheckNullStr(TaxeRec!SortierName) + "'" + "," + "'" + CheckNullStr(TaxeRec!Komprimiert) + "'"
        SQLStr = SQLStr + "," + CStr(CheckNullLong(TaxeRec!StdMenge)) + "," + "'" + CheckNullStr(TaxeRec!NGrösse) + "'" + "," + "'" + CheckNullStr(TaxeRec!Zuzahlung) + "'"
        SQLStr = SQLStr + ")"
        Call Artikel.ActiveConn.Execute(SQLStr, lRecs&, adExecuteNoRecords)
    
        SQLStr = "UPDATE Artikel SET"
        SQLStr = SQLStr + " LagerKz=" + CStr(1)
    '    SQLStr = SQLStr + ", SortierName='" + SortierName + "'"
        SQLStr = SQLStr + ", Name='" + SqlString(Trim(ast.KurzNeu)) + "'"
        SQLStr = SQLStr + ", Menge='" + Trim(ast.MengNeu) + "'"
        SQLStr = SQLStr + ", Einheit='" + ast.meh + "'"
    '    SQLStr = SQLStr + ", Komprimiert='" + Komprimiert + "'"
        SQLStr = SQLStr + ", EK=" + uFormat(ast.Aep, "0.00")
        SQLStr = SQLStr + ", VK=" + uFormat(ast.avp, "0.00")
        SQLStr = SQLStr + ", KP=" + uFormat(ast.kp, "0.00")
        SQLStr = SQLStr + ", MWST='" + SqlString(ast.mw) + "'"
        SQLStr = SQLStr + ", KzAufschlag='" + CStr(Val(ast.ka)) + "'"
        SQLStr = SQLStr + ", WG=" + CStr(Val(ast.wg))
        SQLStr = SQLStr + ", WG1='" + SqlString(ast.wg1) + "'"
        SQLStr = SQLStr + ", WG2='" + SqlString(ast.wg2) + "'"
        SQLStr = SQLStr + ", HerstellerKB='" + SqlString(Trim(ast.herst)) + "'"
        SQLStr = SQLStr + ", Lic='" + SqlString(ast.lic) + "'"
        SQLStr = SQLStr + ", VC='" + SqlString(ast.vc) + "'"
        SQLStr = SQLStr + ", GC='" + SqlString(ast.gc) + "'"
        SQLStr = SQLStr + ", Lac='" + SqlString(ast.Lac) + "'"
        SQLStr = SQLStr + ", Rez='" + SqlString(ast.rez) + "'"
        SQLStr = SQLStr + ", Kas='" + SqlString(ast.kas) + "'"
        SQLStr = SQLStr + ", Kasz='" + SqlString(ast.kasz) + "'"
        SQLStr = SQLStr + ", Zuza=" + CStr(ast.zuza)
        SQLStr = SQLStr + ", VNr='" + SqlString(ast.Vnr) + "'"
        SQLStr = SQLStr + ", Kz='" + SqlString(ast.kz) + "'"
        SQLStr = SQLStr + ", Abl='" + SqlString(ast.abl) + "'"
    '    If (para.Land = "A") Then
    '        SQLStr = SQLStr + ", ArtGruppe=" + CStr(ast.ArtGruppe)
    '        If (Left(ast.wg, 1) = "3") Then
    '            SQLStr = SQLStr + ", PZN2=" + CStr(Val(ast.pzn2))
    '            SQLStr = SQLStr + ", Menge2='" + ast.Meng2 + "'"
    '        End If
    '    End If
        
    '    SQLStr = SQLStr + ", Poslag=" + CStr(ass.Poslag)
    '    SQLStr = SQLStr + ", OptBM=" + uFormat(ass.opt, "0.0")
    '    SQLStr = SQLStr + ", Lief=" + CStr(ass.Lief)
    '    SQLStr = SQLStr + ", BM=" + CStr(ass.bm)
    '    SQLStr = SQLStr + ", MM=" + CStr(ass.MM)
    '    SQLStr = SQLStr + ", vBM=" + CStr(ass.vbm)
    '    SQLStr = SQLStr + ", vMM=" + CStr(ass.vmm)
    '    SQLStr = SQLStr + ", halt='" + SQLString(ass.halt) + "'"
    '
    '    h = sDate(ass.lld)
    '    If (h = "") Then
    '        h = "01.01.1980"
    '    Else
    '        h = Left(h, 2) + "." + Mid(h, 3, 2) + "." + "20" + Right(h, 2)
    '    End If
    '    SQLStr = SQLStr + ", LetztLieferDatum='" + h + "'"
    '
    '    SQLStr = SQLStr + ", LetztLieferMenge=" + CStr(ass.llm)
    '
    '    h = sDate(ass.abl1)
    '    If (h = "") Then
    '        h = "01.01.1980"
    '    Else
    '        h = Left(h, 2) + "." + Mid(h, 3, 2) + "." + "20" + Right(h, 2)
    '    End If
    '    SQLStr = SQLStr + ", AblaufDatum1='" + h + "'"
    '
    '    h = sDate(ass.abl2)
    '    If (h = "") Then
    '        h = "01.01.1980"
    '    Else
    '        h = Left(h, 2) + "." + Mid(h, 3, 2) + "." + "20" + Right(h, 2)
    '    End If
    '    SQLStr = SQLStr + ", AblaufDatum2='" + h + "'"
    '
    '    SQLStr = SQLStr + ", Lag=" + CStr(ass.lag)
    '    SQLStr = SQLStr + ", pp='" + SQLString(ass.pp) + "'"
    '    SQLStr = SQLStr + ", Ean='" + SQLString(ass.ean) + "'"
    
        h2 = Format(Now, "DD.MM.YYYY")
        SQLStr = SQLStr + ", AnlageDatum='" + h2 + "'"
            
    '    SQLStr = SQLStr + ", TaraPlatz=" + CStr(ass.tplatz)
    '    SQLStr = SQLStr + ", TaraLager=" + CStr(ass.tlager)
    '    SQLStr = SQLStr + ", TaraMM=" + CStr(ass.tmm)
    '    SQLStr = SQLStr + ", FilialePlatz=" + CStr(ass.fplatz)
    '    SQLStr = SQLStr + ", FilialeLager=" + CStr(ass.flager)
    '    SQLStr = SQLStr + ", FilialeMM=" + CStr(ass.fmm)
    '    SQLStr = SQLStr + ", Pk=" + CStr(ass.pk)
    '    SQLStr = SQLStr + ", LagerBew='" + SQLString(ass.lagbew) + "'"
    '    SQLStr = SQLStr + ", Lac2='" + SQLString(ass.Lac2) + "'"
    '    SQLStr = SQLStr + ", RowaÜberlagerKz='" + SQLString(ass.RowaUeberLagerKz) + "'"
    '
    '    For i = 1 To 4
    '        SQLStr = SQLStr + ", TaraEinzelPlatz" + CStr(i) + "=" + CStr(ass.Max(i - 1))
    '        SQLStr = SQLStr + ", TaraEinzelLager" + CStr(i) + "=" + CStr(ass.akt(i - 1))
    '        SQLStr = SQLStr + ", TaraEinzelMM" + CStr(i) + "=" + CStr(ass.min(i - 1))
    '    Next i
        
        SQLStr = SQLStr + " WHERE Pzn=" + pzn$
        Call Artikel.ActiveConn.Execute(SQLStr, lRecs&, adExecuteNoRecords)
    End If
End If

InLagerAufnehmen% = True

Call DefErrPop
End Function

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
    Else
        h$ = Chr$(214)
    End If
    .TextMatrix(.row, 0) = h$
    
    .col = 0
    .ColSel = .Cols - 1
End With
KeinRowColChange% = False

'Call ActProgram.SumArtikelListe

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
Dim iArbeitAnzzeilen%

With flxarbeit(0)
    If (.row < .Rows - 1) Then
        .row = .row + 1
        iArbeitAnzzeilen% = (.Height - 90) \ .RowHeight(0)
        If (.TopRow + iArbeitAnzzeilen - 1 <= .row) Then
            .TopRow = .row
        End If
    End If
    .col = 0
    .ColSel = .Cols - 1
End With

Call DefErrPop
End Sub


