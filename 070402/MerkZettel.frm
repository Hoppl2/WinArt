VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{6B7E6392-850A-101B-AFC0-4210102A8DA7}#1.3#0"; "COMCTL32.OCX"
Object = "{FE0065C0-1B7B-11CF-9D53-00AA003C9CB6}#1.1#0"; "COMCT232.OCX"
Begin VB.Form frmMerkzettel 
   Caption         =   "Merkzettel"
   ClientHeight    =   6690
   ClientLeft      =   60
   ClientTop       =   720
   ClientWidth     =   9660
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
   ScaleHeight     =   6690
   ScaleWidth      =   9660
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
            Picture         =   "MerkZettel.frx":1C04
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MerkZettel.frx":1E96
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MerkZettel.frx":21B0
            Key             =   ""
         EndProperty
         BeginProperty ListImage13 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MerkZettel.frx":24CA
            Key             =   ""
         EndProperty
         BeginProperty ListImage14 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MerkZettel.frx":275C
            Key             =   ""
         EndProperty
         BeginProperty ListImage15 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MerkZettel.frx":2A76
            Key             =   ""
         EndProperty
         BeginProperty ListImage16 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MerkZettel.frx":2D08
            Key             =   ""
         EndProperty
         BeginProperty ListImage17 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MerkZettel.frx":2F9A
            Key             =   ""
         EndProperty
         BeginProperty ListImage18 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MerkZettel.frx":32B4
            Key             =   ""
         EndProperty
         BeginProperty ListImage19 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MerkZettel.frx":3546
            Key             =   ""
         EndProperty
         BeginProperty ListImage20 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MerkZettel.frx":37D8
            Key             =   ""
         EndProperty
         BeginProperty ListImage21 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MerkZettel.frx":3A6A
            Key             =   ""
         EndProperty
         BeginProperty ListImage22 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MerkZettel.frx":3D84
            Key             =   ""
         EndProperty
         BeginProperty ListImage23 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MerkZettel.frx":409E
            Key             =   ""
         EndProperty
         BeginProperty ListImage24 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MerkZettel.frx":43B8
            Key             =   ""
         EndProperty
         BeginProperty ListImage25 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MerkZettel.frx":46D2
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
            Picture         =   "MerkZettel.frx":49EC
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MerkZettel.frx":4AFE
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MerkZettel.frx":4D90
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MerkZettel.frx":4EA2
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MerkZettel.frx":5134
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MerkZettel.frx":53C6
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MerkZettel.frx":5658
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MerkZettel.frx":58EA
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MerkZettel.frx":5C04
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MerkZettel.frx":5F1E
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MerkZettel.frx":61B0
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MerkZettel.frx":64CA
            Key             =   ""
         EndProperty
         BeginProperty ListImage13 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MerkZettel.frx":67E4
            Key             =   ""
         EndProperty
         BeginProperty ListImage14 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MerkZettel.frx":6A76
            Key             =   ""
         EndProperty
         BeginProperty ListImage15 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MerkZettel.frx":6D90
            Key             =   ""
         EndProperty
         BeginProperty ListImage16 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MerkZettel.frx":7022
            Key             =   ""
         EndProperty
         BeginProperty ListImage17 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MerkZettel.frx":72B4
            Key             =   ""
         EndProperty
         BeginProperty ListImage18 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MerkZettel.frx":75CE
            Key             =   ""
         EndProperty
         BeginProperty ListImage19 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MerkZettel.frx":76E0
            Key             =   ""
         EndProperty
         BeginProperty ListImage20 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MerkZettel.frx":77F2
            Key             =   ""
         EndProperty
         BeginProperty ListImage21 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MerkZettel.frx":7904
            Key             =   ""
         EndProperty
         BeginProperty ListImage22 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MerkZettel.frx":7C1E
            Key             =   ""
         EndProperty
         BeginProperty ListImage23 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MerkZettel.frx":7F38
            Key             =   ""
         EndProperty
         BeginProperty ListImage24 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MerkZettel.frx":8252
            Key             =   ""
         EndProperty
         BeginProperty ListImage25 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MerkZettel.frx":856C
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
         Caption         =   "Ab&melden"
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

Private Type AusgabeStruct
    pzn As String * 7
    Name As String * 100
    Geloescht As Byte
    ZusatzTextKz As Byte
    LagerKz As Byte
    DSnummer As Long
    Verweis As Long
    Bookmark As Variant
End Type
Dim Ausgabe() As AusgabeStruct

Dim WithEvents opToolbar As clsToolbar
Attribute opToolbar.VB_VarHelpID = -1
Dim opBereich As clsOpBereiche
Dim InfoMain As clsInfoBereich

'Dim InRowColChange%
Dim HochfahrenAktiv%
Dim ProgrammModus%
    
'Dim MerkzettelBookmarks() As Variant

Dim ArtikelStatistik%

Dim AnzAnzeige%

Dim LoeschModus%
Dim LoeschBisDatum As Date

Dim AnzLblAnzahl%

Dim ErstOk%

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
        
        txtMatchcode.Enabled = True
        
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
        
        txtMatchcode.Enabled = False
               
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

Private Sub cmdEsc_Click(Index As Integer)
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

Private Sub cmdToolbar_Click(Index As Integer)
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
If (Index = 0) Then
'    Me.WindowState = vbMinimized
ElseIf (Index <= 8) Then
    Call mnuBearbeitenInd_Click(Index - 1)
ElseIf (Index <= 16) Then
    Call mnuBearbeitenInd_Click(Index)
ElseIf (Index = 19) Then
    Call mnuBeenden_Click
End If

Call DefErrPop
End Sub

Private Sub flxarbeit_DragDrop(Index As Integer, Source As Control, x As Single, Y As Single)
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
Call opToolbar.Move(flxarbeit(Index), picBack(Index), Source, x, Y)
Call DefErrPop
End Sub

Private Sub flxarbeit_DblClick(Index As Integer)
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
cmdOk(Index).Value = True
Call DefErrPop
End Sub

Private Sub flxarbeit_LostFocus(Index As Integer)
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

Private Sub flxInfo_DblClick(Index As Integer)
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
If (Index = 0) Then
    cmdOk(0).Value = True
End If

Call DefErrPop
End Sub

Private Sub flxInfo_DragDrop(Index As Integer, Source As Control, x As Single, Y As Single)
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
Call opToolbar.Move(flxInfo(Index), picBack(Index), Source, x, Y)
Call DefErrPop
End Sub

Private Sub flxInfo_GotFocus(Index As Integer)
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

If (Index = 0) Then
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

Private Sub flxarbeit_GotFocus(Index As Integer)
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
If (Index = 0) Then
    txtFlexBack.SetFocus
    Call FormKurzInfo
End If

Call DefErrPop
End Sub

Private Sub flxarbeit_RowColChange(Index As Integer)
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

If (Index = 0) Then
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

StammdatenPzn$ = ""

Width = frmArtStamm.ScaleWidth - (450 * wpara.BildFaktor)
Height = frmArtStamm.ScaleHeight - (450 * wpara.BildFaktor)
Top = (Screen.Height - Height) / 2
Left = (Screen.Width - Width) / 2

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
Call opToolbar.InitToolbar(Me, INI_DATEI, INI_SECTION, h$)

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
    .Cols = 16
    .Rows = 2
    .FixedRows = 1
    .FormatString = "|^" + Chr$(214) + "|<PZN||<Name|>Menge|^Meh|^BestDat|^LieferDat|>LM|<Lieferant|<Zusatz|>Aep|+|"
    
    .SelectionMode = flexSelectionByRow
    .HighLight = flexHighlightNever
End With
        
mnuBearbeitenInd(MENU_F3).Enabled = False
mnuBearbeitenInd(MENU_F4).Enabled = False
mnuBearbeitenInd(MENU_F7).Enabled = False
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


'mnuBearbeitenZusatzInd(0).Caption = "Alte Eintragungen aus Merkzettel entfernen"
'mnuBearbeitenZusatzInd(0).Enabled = True
'Load mnuBearbeitenZusatzInd(1)
'mnuBearbeitenZusatzInd(1).Caption = "Lagernde Artikel aus Merkzettel entfernen"
'mnuBearbeitenZusatzInd(1).Enabled = True


Call WechselModus(1)
Call WechselModus(0)

Call InitAnimation

HochfahrenAktiv% = False
picBack(0).Visible = True

ErstOk% = True

Call DefErrPop
End Sub

Private Sub lblarbeit_DragDrop(Index As Integer, Source As Control, x As Single, Y As Single)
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
Call opToolbar.Move(lblArbeit(Index), picBack(Index), Source, x, Y)
Call DefErrPop
End Sub

Private Sub lblInfo_DragDrop(Index As Integer, Source As Control, x As Single, Y As Single)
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
Call opToolbar.Move(lblInfo(Index), picBack(Index), Source, x, Y)
Call DefErrPop
End Sub

Private Sub mnuBearbeitenInd_Click(Index As Integer)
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
    pzn$ = .TextMatrix(.row, 0)
    txt$ = Trim(.TextMatrix(.row, 4)) + "  " + Trim(.TextMatrix(.row, 5)) + .TextMatrix(.row, 6)
End With

Select Case Index

    Case MENU_F2
        If (ProgrammModus% = 1) Then
            If (ActiveControl.Name = flxInfo(0).Name) Then
                Call InfoMain.InsertInfoBelegung(flxInfo(0).row)
                opBereich.InfoAnzZeilen = InfoMain.AnzInfoZeilen
                Call opBereich.RefreshBereich
                Call FormKurzInfo
            End If
        Else
            With flxarbeit(0)
                StammdatenPzn$ = .TextMatrix(.row, 0)
            End With
            Unload Me
'            If (KontrollenModus% = 0) Then
'                frmListArt.Show 1
'                If (VerfallBis% > 0) Then
'                    Call HoleArtikelListe
'                End If
'            Else
'                KontrollenTyp% = 0
'                frmVerfallPara.Show 1
'                If (VerfallBis% > 0) Then
'                    FortschrittModus% = 1
'                    frmFortschritt.Show 1
''                    Call SpeicherVerfallListe
'                    Call HoleVerfallListe
'                End If
'            End If
        End If
    
    Case MENU_F3
    
    Case MENU_F5
        If (ProgrammModus% = 1) Then
            If (ActiveControl.Name = flxInfo(0).Name) Then
                Call InfoMain.LoescheInfoBelegung(flxInfo(0).row, (flxInfo(0).col - 1) \ 2)
                opBereich.InfoAnzZeilen = InfoMain.AnzInfoZeilen
                Call opBereich.RefreshBereich
                Call FormKurzInfo
            End If
        Else
            Call LoescheMerkzettelZeile
            Call NaechsteMerkzettelZeile
        End If
        
    Case MENU_F6
        frmDruckParam.Show 1
    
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

Private Sub mnuBearbeitenZusatzInd_Click(Index As Integer)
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

LoeschModus% = Index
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
    .text = Chr$(1)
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

Private Sub mnuToolbarPositionInd_Click(Index As Integer)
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

opToolbar.Position = Index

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

Private Sub picBack_DragDrop(Index As Integer, Source As Control, x As Single, Y As Single)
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
Call opToolbar.Move(picBack(Index), picBack(Index), Source, x, Y)
Call DefErrPop
End Sub

Private Sub picBack_MouseMove(Index As Integer, Button As Integer, Shift As Integer, x As Single, Y As Single)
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

Public Sub cmdOk_Click(Index As Integer)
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
            Call FormKurzInfo
        End If
    End If
ElseIf (ActiveControl.Name = flxarbeit(0).Name) Then
'    Call EditSatz
    With flxarbeit(0)
        StammdatenPzn$ = .TextMatrix(.row, 0)
    End With
    Unload Me
ElseIf (ActiveControl.Name = txtMatchcode.Name) Then
    h$ = RTrim(UCase(txtMatchcode.text))
    If (Left$(h$, 1) = "#") Then h$ = Mid$(h$, 2)
    erg% = SuchArtikel%(h$, opBereich.ArbeitAnzZeilen)
    If (Asc(h$) < 32) Then
        txtMatchcode.text = ""
    End If
ElseIf (ActiveControl.Name = txtFlexBack.Name) Then
    With flxarbeit(0)
        StammdatenPzn$ = .TextMatrix(.row, 0)
        StammdatenPzn$ = Format$(Ausgabe(.row - 1).pzn, "0000000")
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
pzn$ = RTrim$(flxarbeit(0).TextMatrix(row%, 0))
If (pzn$ = "XXXXXXX") Then Call DefErrPop: Exit Sub
If (Len(pzn$) <> 7) Then Call DefErrPop: Exit Sub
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
    Call ZeigeInfoZusatz(pzn$)
End If

FabsErrf% = ass.IndexSearch(0, pzn$, FabsRecno&)
If (FabsErrf% = 0) Then
    mnuBearbeitenInd(MENU_SF5).Enabled = True
Else
    mnuBearbeitenInd(MENU_SF5).Enabled = False
End If
cmdToolbar(12).Enabled = mnuBearbeitenInd(MENU_SF5).Enabled

mnuBearbeitenInd(MENU_F2).Enabled = Not (mnuBearbeitenInd(MENU_SF5).Enabled)
cmdToolbar(1).Enabled = mnuBearbeitenInd(MENU_F2).Enabled

Call DefErrPop
End Sub

Sub ZeigeInfoBereichAdd(sLifDat$, Index%)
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

With flxInfo(Index%)
    .Redraw = False
    
    .row = 0
    .col = 0
    .CellFontBold = True
    .CellForeColor = .ForeColor
    
    Lief% = Asc(sLifDat$)
    lif.GetRecord (Lief% + 1)
    h$ = RTrim$(lif.kurz)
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
    
    .ColWidth(0) = 0
    .ColWidth(1) = 0    'TextWidth(String(2, "X"))
    .ColWidth(2) = TextWidth(String(7, "9"))
    .ColWidth(3) = 0
    .ColWidth(4) = 0
    .ColWidth(5) = TextWidth(String(6, "9"))
    .ColWidth(6) = TextWidth(String(3, "X"))
    .ColWidth(7) = TextWidth("99.99.9999")
    .ColWidth(8) = TextWidth("99.99.9999")
    .ColWidth(9) = TextWidth(String(5, "9"))
    .ColWidth(10) = TextWidth(String(7, "X"))
    .ColWidth(11) = TextWidth(String(7, "X"))
    .ColWidth(12) = 0   'TextWidth(String(7, "9"))
    .ColWidth(13) = TextWidth(String(1, "X"))
    .ColWidth(14) = 0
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
    .ColWidth(4) = iColWidth%
    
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
Dim i%, spBreite%

On Error Resume Next

ReDim Preserve Ausgabe(opBereich.ArbeitAnzZeilen - 1)
AnzAnzeige% = opBereich.ArbeitAnzZeilen - 1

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

'Sub HoleMerkzettel()
''DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
'Call DefErrFnc("HoleMerkzettel")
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
'Dim i%, j%, drucken%, IntStreichungTyp%, VkLagerTyp%, NurVbm%, NurEigene%, NurKurzLäufer%, erg%
'Dim lRecno&, AltRecno&, lAnz&
'Dim iWert!
'Dim NettoVk#, RohAufschlag#
'Dim h$, key$, AltKey$, pzn$, s$, vbm$
'Dim ArtStat1 As clsArtStatistik
'
'Call StartAnimation(Me, "Merkzettel wird eingelesen ...")
'
''lAnz& = 0
'
'Set MerkzettelRec = MerkzettelDB.OpenRecordset("Merkzettel", dbOpenTable)
'MerkzettelRec.index = "Txt"
'
'With flxarbeit(0)
'    .Redraw = False
'    .Rows = .FixedRows
'
'    If (MerkzettelRec.RecordCount > 0) Then
'        MerkzettelRec.MoveLast
'        lAnz& = MerkzettelRec.RecordCount
'
'        ReDim MerkzettelBookmarks(lAnz&)
'
'        MerkzettelRec.MoveFirst
'        Do
'            If (MerkzettelRec.EOF) Then
'                Exit Do
'            End If
'
'            .Rows = .Rows + 1
'
'            .row = .Rows - 1
'            MerkzettelBookmarks(.row) = MerkzettelRec.Bookmark
'
'            Call ZeigeMerkzettelZeile
'
'            MerkzettelRec.MoveNext
'        Loop
'    Else
'        .AddItem vbTab + vbTab + "(leere Liste)"
'    End If
'
'    .FillStyle = flexFillRepeat
'    .row = 0
'    .col = 1
'    .RowSel = .Rows - 1
'    .ColSel = .col
'    .CellFontName = "Symbol"
'    .FillStyle = flexFillSingle
'
'    .row = .FixedRows
'    .col = 0
'    .ColSel = .Cols - 1
'
'    .Redraw = True
'End With
'
'Call StopAnimation(Me)
'
'Call DefErrPop
'End Sub

Function MachMerkzettelZeile$()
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
Dim lBack&
Dim h$, h2$, s$, LiefName$, ArtName$, ArtMenge$, ArtMeh$, zusatz$, KontrollChar$
Dim SQLStr$, ZusInfo$, bPzn$, bText$, bFlag$, bBestDatum$, bLieferDatum$, sAep$
Dim ret$

'KeinRowColChange% = True

bPzn$ = MerkzettelRec!pzn
bText$ = MerkzettelRec!txt
bGeloescht% = MerkzettelRec!loesch
bLm% = MerkzettelRec!lm
bLief% = MerkzettelRec!Lief

bBestDatum$ = Format(MerkzettelRec!BestellDatum, "dd.mm.yy")
bLieferDatum$ = Format(MerkzettelRec!LieferDatum, "dd.mm.yy")

LiefName$ = ""
If (bLief% > 0) And (bLief% <= lif.AnzRec) Then
    lif.GetRecord (bLief% + 1)
    h2$ = lif.kurz
'    If (Trim(h2$) = "") Then h2$ = "???"
    If (Trim(h2$) = "") Or (Asc(Left$(h2$, 1)) < 32) Then
        h2$ = Format(bLief%, "0")
    End If
    LiefName$ = h2$
End If

If (bPzn$ = "9999999") Then
    h$ = RTrim$(bText$)
    Call OemToChar(h$, h$)
    ArtName$ = h$
    ArtMenge$ = ""
    ArtMeh$ = ""
Else
    h$ = RTrim(Left$(bText$, 34))
    Call OemToChar(h$, h$)
    l% = Len(h$)
    xAktiv% = False
    For j% = l% To 2 Step -1
        h2$ = Mid$(h$, j%, 1)
        If (h2$ = " ") Then Exit For
        If (xAktiv%) And (InStr("0123456789", h2$) <= 0) Then Exit For
        If (InStr("xX", h2$) > 0) Then xAktiv% = True
    Next j%
    If (j% > 2) Then
        ArtName$ = Left$(h$, j%)
        ArtMenge$ = Mid$(h$, j% + 1)
    Else
        ArtName$ = h$
        ArtMenge$ = ""
    End If
    ArtMeh$ = Mid$(bText$, 35)
End If

zusatz$ = ""
If (bLm% = 0) Then
    zusatz$ = zusatz$ + "Anfrage "
End If
If (bGeloescht%) Then
    zusatz$ = "Gelöscht"
End If

KontrollChar$ = " "
'If (bFlag$ = "*") Then
'    KontrollChar$ = Chr$(214)
'End If

ZusInfo$ = ""
If (bPzn$ <> "") And (bPzn$ <> "9999999") Then
    FabsErrf% = arttext.IndexSearch(0, bPzn$, FabsRecno&)
    If (FabsErrf% = 0) Then
        ZusInfo$ = "+"
    End If
End If

sAep$ = ""
'If (bPzn$ <> "9999999") Then
'    SQLStr$ = "SELECT * FROM TAXE WHERE PZN = " + bPzn$
'    Set TaxeRec = TaxeDB.OpenRecordset(SQLStr$)
'    If (TaxeRec.EOF = False) Then
'        sAep$ = Format(TaxeRec!EK / 100, "0.00")
'    End If
'End If


'With flxarbeit(0)
'
'    col% = .col
'
'    iItalic% = False
'    lBack& = vbButtonFace
'
'    If (bGeloescht%) Then
'        lBack& = wpara.FarbeDunklerBereich  ' FarbeGray& 'vbGrayText
'        iItalic% = True
'    End If
'
'    .FillStyle = flexFillRepeat
'    .col = 0
'    .ColSel = .Cols - 1
'    .CellFontItalic = iItalic%
'    .CellBackColor = lBack&
'    .FillStyle = flexFillSingle
'
'    .col = 1
'    .CellFontName = "Symbol"
'
'    row% = .row
'    .TextMatrix(row%, 0) = bPzn$
'    .TextMatrix(row%, 1) = KontrollChar$
'    .TextMatrix(row%, 2) = bPzn$
'    .TextMatrix(row%, 3) = ""   'Format(lRecno&, "0")
'    .TextMatrix(row%, 4) = ArtName$
'    .TextMatrix(row%, 5) = ArtMenge$
'    .TextMatrix(row%, 6) = ArtMeh$
'    .TextMatrix(row%, 7) = bBestDatum$
'    .TextMatrix(row%, 8) = bLieferDatum$
'    .TextMatrix(row%, 9) = Format(bLm%, "0")
'    .TextMatrix(row%, 10) = LiefName$
'    .TextMatrix(row%, 11) = zusatz$
'    .TextMatrix(row%, 12) = sAep$
'    .TextMatrix(row%, 13) = ZusInfo$
'    .TextMatrix(row%, 14) = bFlag$
'
'    .col = col%
'End With

ret$ = bPzn$
ret$ = ret$ + vbTab + KontrollChar$
ret$ = ret$ + vbTab + bPzn$
ret$ = ret$ + vbTab + ""
ret$ = ret$ + vbTab + ArtName$
ret$ = ret$ + vbTab + ArtMenge$
ret$ = ret$ + vbTab + ArtMeh$
ret$ = ret$ + vbTab + bBestDatum$
ret$ = ret$ + vbTab + bLieferDatum$
ret$ = ret$ + vbTab + Format(bLm%, "0")
ret$ = ret$ + vbTab + LiefName$
ret$ = ret$ + vbTab + zusatz$
ret$ = ret$ + vbTab + sAep$
ret$ = ret$ + vbTab + ZusInfo$
ret$ = ret$ + vbTab + bFlag$
ret$ = ret$ + vbTab

MachMerkzettelZeile$ = ret$

'KeinRowColChange% = False

Call DefErrPop
End Function

Private Sub flxarbeit_KeyPress(Index As Integer, KeyAscii As Integer)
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

If (Index = 0) Then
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
Dim RkLaufNr&
Dim h$, KalkText$, DirektWerte$
Static aRkLaufNr&, aFlexRow%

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

        aRkLaufNr& = -1&
        aFlexRow% = .row
'        .HighLight = flexHighlightWithFocus
        KeinRowColChange% = False
    Else
        RkLaufNr& = Val(.TextMatrix(.row, 3))
        If (RkLaufNr& <> aRkLaufNr&) Or (aFlexRow% <> .row) Then

'            .HighLight = flexHighlightNever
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
            
            aRkLaufNr& = RkLaufNr&
            aFlexRow% = .row
'            .HighLight = flexHighlightWithFocus
            
            KeinRowColChange% = False

            ZeilenWechsel% = True
        End If

    End If
            
    .col = 0
    .ColSel = .Cols - 1
            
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

Call GeloeschteWeg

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

'Sub ToggleMerkzettelZeile()
''DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
'Call DefErrFnc("ToggleMerkzettelZeile")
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
'Dim i%, MarkZeile%, ok%
'Dim lRecno&
'Dim bFlag$, MarkPzn$, MarkText$
'
'With flxarbeit(0)
'    lRecno& = xVal(.TextMatrix(.row, 3))
'    BESORGT.GetRecord (lRecno& + 1)
'    bFlag$ = BESORGT.Flag
'
'    ok% = True
'    If (bFlag$ <> "*") Then
'        'Prüfung nur wenn Zeile noch nicht selektiert
'        MarkZeile% = 0
'        For i% = .FixedRows To (.Rows - 1)
'            If (Trim(.TextMatrix(i%, 1)) <> "") Then
'                MarkZeile% = i%
'                Exit For
'            End If
'        Next i%
'
'        If (MarkZeile% > 0) Then
'            ok% = 0
'            MarkPzn$ = .TextMatrix(MarkZeile%, 0)
'            If (MarkPzn$ = "") Or (MarkPzn$ = "9999999") Then
'                MarkText$ = .TextMatrix(MarkZeile%, 4)
'                If (MarkText$ = .TextMatrix(.row, 4)) Then
'                    ok% = True
'                End If
'            ElseIf (.TextMatrix(.row, 0) = MarkPzn$) Then
'                ok% = True
'            End If
'        End If
'    End If
'
'    If (ok%) Then
'        If (bFlag$ = "*") Then
'            bFlag$ = " "
'        Else
'            bFlag$ = "*"
'        End If
'        BESORGT.Flag = bFlag$
'        BESORGT.PutRecord (lRecno& + 1)
'        Call ZeigeMerkzettelZeile(lRecno&)
'    End If
'End With
'
'Call DefErrPop
'End Sub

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

If (MerkzettelRec.RecordCount = 0) Then
    Call DefErrPop: Exit Sub
End If

txtMatchcode.text = Chr$(1)
txtMatchcode.SetFocus
cmdOk(0).Value = True

If (LoeschModus% = 0) Then
    sDatum$ = ""
    Do
        sDatum$ = Trim(InputBox("Alle Merkzettel-Eintragungen löschen mit Bestelldatum bis inkl.", "Löschen des Merkzettels", sDatum$))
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

MitFrage% = (MsgBox("Einzelbestätigung bei jedem passenden Eintrag ?", vbQuestion Or vbYesNo Or vbDefaultButton1) = vbYes)

Set MerkzettelRec = MerkzettelDB.OpenRecordset("Merkzettel", dbOpenTable)
MerkzettelRec.Index = "Txt"

If (MitFrage%) Then
    Call LoescheMerkzettelMitFragen
Else
    FortschrittModus% = 3
    frmFortschritt.Show 1
End If

txtMatchcode.text = Chr$(1)
txtMatchcode.SetFocus
cmdOk(0).Value = True

'With flxarbeit(0)
'    .HighLight = flexHighlightAlways
'    .TopRow = .FixedRows
'    For i% = 1 To (.Rows - 1)
'        MerkzettelRec.Bookmark = MerkzettelBookmarks(i%)
'        bLoesch% = MerkzettelRec!loesch
'        If (bLoesch% = 0) Then
'            gef% = 0
'            If (LoeschModus% = 0) Then
'                gef% = (DateDiff("d", LoeschBisDatum, MerkzettelRec!BestellDatum) <= 0)
'            Else
'                pzn$ = MerkzettelRec!pzn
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
'                    MerkzettelRec.Edit
'                    bLoesch% = MerkzettelRec!loesch
'                    bLoesch% = 1
'                    MerkzettelRec!loesch = bLoesch%
'                    MerkzettelRec.Update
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

MerkzettelRec.MoveLast
ErstMax& = MerkzettelRec.RecordCount

MerkzettelRec.MoveFirst
Do
    If (MerkzettelRec.EOF) Then
        Exit Do
    End If
    
    iBookmark = MerkzettelRec.Bookmark
    
    bLoesch% = MerkzettelRec!loesch
    If (bLoesch% = 0) Then
        gef% = 0
        If (LoeschModus% = 0) Then
            gef% = (DateDiff("d", LoeschBisDatum, MerkzettelRec!BestellDatum) <= 0)
        Else
            pzn$ = MerkzettelRec!pzn
            If (Val(pzn$) > 0) And (pzn$ <> "9999999") Then
                FabsErrf% = ast.IndexSearch(0, pzn$, FabsRecno&)
                gef% = (FabsErrf% = 0)
            End If
        End If
        If (gef%) Then
            Call SuchArtikelTrue(0)
            MerkzettelRec.Bookmark = iBookmark
            With flxarbeit(0)
                .HighLight = flexHighlightAlways
                .row = 1
                .col = 0
                .ColSel = .Cols - 1
            End With
            
            iErg% = MsgBox("Unterlegten Eintrag löschen ?", vbQuestion Or vbYesNoCancel Or vbDefaultButton1)
            If (iErg% = vbYes) Then
                gef% = True
            ElseIf (iErg% = vbNo) Then
                gef% = 0
            Else
                Exit Do
            End If
        End If
        If (gef%) Then
            MerkzettelRec.Edit
            MerkzettelRec!loesch = 1
            MerkzettelRec.Update
            
            Call ZeigeMerkzettelZeile(0)
        End If
    End If
    
    
    MerkzettelRec.MoveNext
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

MerkzettelRec.MoveLast
ErstMax& = MerkzettelRec.RecordCount

frmFortschritt!prgBestVors.Max = ErstMax&
StartZeit! = Timer
AnzGef& = 0
i& = 0

MerkzettelRec.MoveFirst
Do
    If (MerkzettelRec.EOF) Then
        Exit Do
    End If
    
    bLoesch% = MerkzettelRec!loesch
    If (bLoesch% = 0) Then
        gef% = 0
        If (LoeschModus% = 0) Then
            gef% = (DateDiff("d", LoeschBisDatum, MerkzettelRec!BestellDatum) <= 0)
        Else
            pzn$ = MerkzettelRec!pzn
            If (Val(pzn$) > 0) And (pzn$ <> "9999999") Then
                FabsErrf% = ast.IndexSearch(0, pzn$, FabsRecno&)
                gef% = (FabsErrf% = 0)
            End If
        End If
        If (gef%) Then
            MerkzettelRec.Edit
            MerkzettelRec!loesch = 1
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

'With flxarbeit(0)
'    lRecno& = xVal(.TextMatrix(.row, 3))
'    BESORGT.GetRecord (lRecno& + 1)
'    bFlag$ = BESORGT.Flag
'    If (bFlag$ = "#") Then
'        bFlag$ = " "
'    Else
'        bFlag$ = "#"
'    End If
'    BESORGT.Flag = bFlag$
'    BESORGT.PutRecord (lRecno& + 1)
'    Call ZeigeMerkzettelZeile(lRecno&)
'End With

With flxarbeit(0)
    MerkzettelRec.Bookmark = Ausgabe(.row - 1).Bookmark
    MerkzettelRec.Edit
    bLoesch% = MerkzettelRec!loesch
    bLoesch% = (bLoesch% + 1) Mod 2
    MerkzettelRec!loesch = bLoesch%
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
    
Set MerkzettelRec = MerkzettelDB.OpenRecordset("Merkzettel", dbOpenTable)
MerkzettelRec.Index = "Txt"

If (MerkzettelRec.RecordCount > 0) Then
    MerkzettelRec.MoveFirst
    Do
        If (MerkzettelRec.EOF) Then
            Exit Do
        End If
        
        bLoesch% = MerkzettelRec!loesch
        If (bLoesch%) Then
            MerkzettelRec.Delete
        End If
        
        MerkzettelRec.MoveNext
    Loop
End If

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
    Call FormKurzInfo
    KeinRowColChange% = False
End With

Call DefErrPop
End Sub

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
Dim AltRecno&
Dim h$, AltKey$

SuchWeiter% = False

MerkzettelRec.Bookmark = Ausgabe(ind%).Bookmark
If (Typ%) Then
    MerkzettelRec.MoveNext
    If (MerkzettelRec.EOF = False) Then SuchWeiter% = True
Else
    MerkzettelRec.MovePrevious
    If (MerkzettelRec.BOF = False) Then SuchWeiter% = True
End If

Call DefErrPop
End Function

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
Dim Lief%
Dim zu!
Dim Ek#, VK#
Dim h$, h2$, char$, zuza$, zusa$, SQLStr$, pzn$, LiefName$

pzn$ = MerkzettelRec!pzn

With Ausgabe(pos%)
    
    .pzn = pzn$
    .Name = MachMerkzettelZeile$
    
    .Geloescht = MerkzettelRec!loesch
    
    .Verweis = Len(RTrim(Ausgabe(pos%).Name))
    
    .LagerKz = 1
    .ZusatzTextKz = 1
    If (pzn$ <> "") And (pzn$ <> "9999999") Then
        FabsErrf% = ass.IndexSearch(0, pzn$, FabsRecno&)
        If (FabsErrf% = 0) Then
            .LagerKz = 2
        End If
        
        FabsErrf% = arttext.IndexSearch(0, pzn$, FabsRecno&)
        If (FabsErrf% = 0) Then
            .ZusatzTextKz = 2
        End If
    End If
    
    .Bookmark = MerkzettelRec.Bookmark
End With

Call DefErrPop
End Sub

Function SuchArtikel%(such$, iArbeitAnzzeilen%)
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
Dim InhMenge&
Dim SQLStr$, nSuch$, ch$, oMatchModus%
Dim iBookmark As Variant

SuchArtikel% = True

Call ZeigeAnzahl

'iOrgSuch$ = Such$

If (such$ = "") Then such$ = Space$(10)
l% = Len(such$)
If (l% = 8) And (Left$(such$, 1) = "-") Then such$ = Mid$(such$, 2)
If ((l% >= 10) And (((Left$(such$, 1) = "*") And (Mid$(such$, l%, 1) = "*")) Or (InStr(such$, "PZN") > 0))) Then
    nSuch$ = ""
    For i% = 1 To l%
        ch$ = Mid$(such$, i%, 1)
        If (InStr("0123456789", ch$) > 0) Then
            nSuch$ = nSuch$ + ch$
        End If
    Next i%
    such$ = nSuch$
End If

l% = Len(such$)

IstCode% = False
If (l% >= 7) Then
    IstCode% = True
    For i% = 1 To l%
        ch$ = Mid$(such$, i%, 1)
        If (InStr("0123456789", ch$) <= 0) Then
            IstCode% = False
            Exit For
        End If
    Next i%
End If

If (IstCode%) Then
    nSuch$ = Right$(Space$(13) + such$, 13)
    FabsErrf% = ass.IndexSearch(1, nSuch$, FabsRecno&)
    If (FabsErrf% = 0) Then
        ass.GetRecord (FabsRecno& + 1)
        such$ = ass.pzn
    Else
        If (Len(such$) > 7) Then such$ = Mid$(nSuch$, 6, 7)
    End If
    
'    SQLStr$ = "SELECT * FROM MERKZETTEL WHERE PZN = '" + Such$ + "'"
'    Set MerkzettelRec = MerkzettelDB.OpenRecordset(SQLStr$)
    Set MerkzettelRec = MerkzettelDB.OpenRecordset("Merkzettel", dbOpenTable)
    MerkzettelRec.Index = "Pzn"
    MerkzettelRec.Seek "=", such$
    If (MerkzettelRec.NoMatch = False) Then
        Call SuchArtikelTrue(True)
    Else
        SuchArtikel% = False
    End If
    
    Call DefErrPop: Exit Function
End If

If (such$ = "") Then such$ = Space$(10)
l% = Len(such$)

IstPzn% = True
TextSuche% = False
For i% = 1 To l%
    ch$ = Mid$(such$, i%, 1)
    If (InStr("0123456789", ch$) = 0) Then
        IstPzn% = False
'        Exit For
    End If
    If (InStr(",:*?<>", ch$) > 0) Then
        TextSuche% = True
    End If
Next i%

Set MerkzettelRec = MerkzettelDB.OpenRecordset("Merkzettel", dbOpenTable)
MerkzettelRec.Index = "Txt"
MerkzettelRec.Seek ">=", such$
If (MerkzettelRec.NoMatch = True) Then
    SuchArtikel% = False
Else
'        Call Umspeichern("", 0)
End If

If (SuchArtikel% = True) Then
    Call SuchArtikelTrue(IstPzn%)
End If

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
    OrgBookmark = MerkzettelRec.Bookmark
    MerkzettelRec.Index = "Txt"
    MerkzettelRec.Bookmark = OrgBookmark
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
Dim iRec As Recordset

Set MerkzettelRec = MerkzettelDB.OpenRecordset("Merkzettel", dbOpenTable)
MerkzettelRec.Index = "Txt"

lAnz& = MerkzettelRec.RecordCount
If (lAnz& > 0) Then
    MerkzettelRec.MoveLast
    lAnz& = MerkzettelRec.RecordCount
End If
lblAnzahl(0).Visible = (lAnz& > 0)
lblAnzahlWert(0).Visible = (lAnz& > 0)
lblAnzahlWert(0).Caption = Format(lAnz&, "0")

If (lAnz& > 0) Then
    SQLStr$ = "SELECT COUNT(Loesch) AS bLoesch FROM Merkzettel WHERE Loesch>0"
    Set iRec = MerkzettelDB.OpenRecordset(SQLStr$)
    If (iRec.EOF = False) Then
        lAnz& = iRec!bLoesch
    End If
End If
lblAnzahl(1).Visible = (lAnz& > 0)
lblAnzahlWert(1).Visible = (lAnz& > 0)
lblAnzahlWert(1).Caption = Format(lAnz&, "0")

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
        pzn$ = Left$(s$, 7)
        
        FabsErrf% = ast.IndexSearch(0, pzn$, FabsRecno&)
        If (FabsErrf% = 0) Then
            ast.GetRecord (FabsRecno& + 1)
            
            h$ = ast.pzn + vbTab + ast.kurz + vbTab + ast.meng + vbTab + ast.meh + vbTab
            h2$ = Mid$(s$, 8)
            h$ = h$ + Left$(h2, 2) + "." + Mid$(h2$, 3, 2) + "." + Mid$(h2$, 5) + vbTab
        
            FabsErrf% = ass.IndexSearch(0, pzn$, FabsRecno&)
            If (FabsErrf% = 0) Then
                ass.GetRecord (FabsRecno& + 1)
                h$ = h$ + Format(ass.bm, "0") + vbTab
                h$ = h$ + Format(ass.mm, "0") + vbTab
            Else
                h$ = h$ + vbTab
                h$ = h$ + vbTab
            End If
                    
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

If (MsgBox("Liste löschen?", vbQuestion Or vbYesNo Or vbDefaultButton1) = vbYes) Then
    h$ = "AusMerkz.DAT"
    On Error Resume Next
    Kill h$
    On Error GoTo DefErr
End If

DruckeListeAufLagerGenommen% = Not (ErstZeile%)

Call DefErrPop
End Function

Function MachMerkzettelDruckZeile$()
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
Dim j%, l%, bLm%, bLief%, xAktiv%, bGeloescht%
Dim ret$, h$, h2$, bPzn$, bText$, bFlag$, bBestDatum$, bLieferDatum$, LiefName$
Dim ArtName$, ArtMenge$, ArtMeh$, zusatz$, sAep$

bPzn$ = MerkzettelRec!pzn
bText$ = MerkzettelRec!txt
bGeloescht% = MerkzettelRec!loesch
bLm% = MerkzettelRec!lm
bLief% = MerkzettelRec!Lief

bBestDatum$ = Format(MerkzettelRec!BestellDatum, "dd.mm.yy")
bLieferDatum$ = Format(MerkzettelRec!LieferDatum, "dd.mm.yy")

LiefName$ = ""
If (bLief% > 0) And (bLief% <= lif.AnzRec) Then
    lif.GetRecord (bLief% + 1)
    h2$ = lif.kurz
'    If (Trim(h2$) = "") Then h2$ = "???"
    If (Trim(h2$) = "") Or (Asc(Left$(h2$, 1)) < 32) Then
        h2$ = Format(bLief%, "0")
    End If
    LiefName$ = h2$
End If

If (bPzn$ = "9999999") Then
    h$ = RTrim$(bText$)
    Call OemToChar(h$, h$)
    ArtName$ = h$
    ArtMenge$ = ""
    ArtMeh$ = ""
Else
    h$ = RTrim(Left$(bText$, 34))
    Call OemToChar(h$, h$)
    l% = Len(h$)
    xAktiv% = False
    For j% = l% To 2 Step -1
        h2$ = Mid$(h$, j%, 1)
        If (h2$ = " ") Then Exit For
        If (xAktiv%) And (InStr("0123456789", h2$) <= 0) Then Exit For
        If (InStr("xX", h2$) > 0) Then xAktiv% = True
    Next j%
    If (j% > 2) Then
        ArtName$ = Left$(h$, j%)
        ArtMenge$ = Mid$(h$, j% + 1)
    Else
        ArtName$ = h$
        ArtMenge$ = ""
    End If
    ArtMeh$ = Mid$(bText$, 35)
End If

zusatz$ = ""
If (bLm% = 0) Then
    zusatz$ = zusatz$ + "Anfrage "
End If
If (bGeloescht%) Then
    zusatz$ = "Gelöscht"
End If

sAep$ = ""
If (bPzn$ <> "9999999") Then
    SQLStr$ = "SELECT * FROM TAXE WHERE PZN = " + bPzn$
    Set TaxeRec = TaxeDB.OpenRecordset(SQLStr$)
    If (TaxeRec.EOF = False) Then
        sAep$ = Format(TaxeRec!Ek / 100, "0.00")
    End If
End If

ret$ = ""
ret$ = ret$ + bPzn$ + vbTab
ret$ = ret$ + ArtName$ + vbTab
ret$ = ret$ + ArtMenge$ + vbTab
ret$ = ret$ + ArtMeh$ + vbTab
ret$ = ret$ + bBestDatum$ + vbTab
ret$ = ret$ + bLieferDatum$ + vbTab
ret$ = ret$ + Format(bLm%, "0") + vbTab
ret$ = ret$ + LiefName$ + vbTab
ret$ = ret$ + zusatz$ + vbTab
ret$ = ret$ + sAep$ + vbTab

MachMerkzettelDruckZeile$ = ret$

Call DefErrPop
End Function


