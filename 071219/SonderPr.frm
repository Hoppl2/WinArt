VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{6B7E6392-850A-101B-AFC0-4210102A8DA7}#1.3#0"; "COMCTL32.OCX"
Object = "{FE0065C0-1B7B-11CF-9D53-00AA003C9CB6}#1.1#0"; "COMCT232.OCX"
Begin VB.Form frmSonderPr 
   BorderStyle     =   1  'Fest Einfach
   Caption         =   "Matchcode - Auswahl"
   ClientHeight    =   7890
   ClientLeft      =   240
   ClientTop       =   630
   ClientWidth     =   11655
   Icon            =   "SonderPr.frx":0000
   KeyPreview      =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   7890
   ScaleWidth      =   11655
   WindowState     =   2  'Maximiert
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
      ScaleHeight     =   300
      ScaleWidth      =   1035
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
      ScaleWidth      =   14775
      TabIndex        =   3
      TabStop         =   0   'False
      Top             =   360
      Width           =   14775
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
            Picture         =   "SonderPr.frx":137C
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "SonderPr.frx":1696
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "SonderPr.frx":17A8
            Key             =   ""
         EndProperty
         BeginProperty ListImage13 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "SonderPr.frx":1AC2
            Key             =   ""
         EndProperty
         BeginProperty ListImage14 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "SonderPr.frx":1D54
            Key             =   ""
         EndProperty
         BeginProperty ListImage15 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "SonderPr.frx":1FE6
            Key             =   ""
         EndProperty
         BeginProperty ListImage16 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "SonderPr.frx":2278
            Key             =   ""
         EndProperty
         BeginProperty ListImage17 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "SonderPr.frx":238A
            Key             =   ""
         EndProperty
         BeginProperty ListImage18 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "SonderPr.frx":249C
            Key             =   ""
         EndProperty
         BeginProperty ListImage19 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "SonderPr.frx":25AE
            Key             =   ""
         EndProperty
         BeginProperty ListImage20 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "SonderPr.frx":2840
            Key             =   ""
         EndProperty
         BeginProperty ListImage21 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "SonderPr.frx":2952
            Key             =   ""
         EndProperty
         BeginProperty ListImage22 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "SonderPr.frx":2BE4
            Key             =   ""
         EndProperty
         BeginProperty ListImage23 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "SonderPr.frx":2EFE
            Key             =   ""
         EndProperty
         BeginProperty ListImage24 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "SonderPr.frx":3218
            Key             =   ""
         EndProperty
         BeginProperty ListImage25 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "SonderPr.frx":3532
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
            Picture         =   "SonderPr.frx":384C
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "SonderPr.frx":3ADE
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "SonderPr.frx":3DF8
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "SonderPr.frx":4112
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "SonderPr.frx":4224
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "SonderPr.frx":44B6
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "SonderPr.frx":47D0
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "SonderPr.frx":48E2
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "SonderPr.frx":4BFC
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "SonderPr.frx":4F16
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "SonderPr.frx":5230
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "SonderPr.frx":54C2
            Key             =   ""
         EndProperty
         BeginProperty ListImage13 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "SonderPr.frx":57DC
            Key             =   ""
         EndProperty
         BeginProperty ListImage14 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "SonderPr.frx":5A6E
            Key             =   ""
         EndProperty
         BeginProperty ListImage15 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "SonderPr.frx":5D00
            Key             =   ""
         EndProperty
         BeginProperty ListImage16 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "SonderPr.frx":5F92
            Key             =   ""
         EndProperty
         BeginProperty ListImage17 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "SonderPr.frx":6224
            Key             =   ""
         EndProperty
         BeginProperty ListImage18 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "SonderPr.frx":64B6
            Key             =   ""
         EndProperty
         BeginProperty ListImage19 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "SonderPr.frx":6748
            Key             =   ""
         EndProperty
         BeginProperty ListImage20 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "SonderPr.frx":69DA
            Key             =   ""
         EndProperty
         BeginProperty ListImage21 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "SonderPr.frx":6C6C
            Key             =   ""
         EndProperty
         BeginProperty ListImage22 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "SonderPr.frx":6EFE
            Key             =   ""
         EndProperty
         BeginProperty ListImage23 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "SonderPr.frx":7218
            Key             =   ""
         EndProperty
         BeginProperty ListImage24 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "SonderPr.frx":7532
            Key             =   ""
         EndProperty
         BeginProperty ListImage25 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "SonderPr.frx":784C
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
         Caption         =   "&Wechsel"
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
         Caption         =   "&Infotext"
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
         Caption         =   "&Bestell-Status"
         Index           =   9
         Shortcut        =   +{F2}
      End
      Begin VB.Menu mnuBearbeitenInd 
         Caption         =   "&Kalkulationsparameter"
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
         Caption         =   "&Preisg. Packungsgröße"
         Index           =   13
         Shortcut        =   +{F6}
      End
      Begin VB.Menu mnuBearbeitenInd 
         Caption         =   "&Importe/Original"
         Index           =   14
         Shortcut        =   +{F7}
      End
      Begin VB.Menu mnuBearbeitenInd 
         Caption         =   "&Aut Idem"
         Index           =   15
         Shortcut        =   +{F8}
      End
      Begin VB.Menu mnuBearbeitenInd 
         Caption         =   "Eingabe &wiederholen"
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

Private Type DosSonderPreisType
  pzn As String * 7
  abDat As String * 2
  bisDat As String * 2
  Preis As Double
  Auswahl As String * 20
End Type
Dim DosSonderPr As DosSonderPreisType

Dim WithEvents opToolbar As clsToolbar
Attribute opToolbar.VB_VarHelpID = -1
Dim opBereich As clsOpBereiche
Dim InfoMain As clsInfoBereich
'Dim ArbeitMain As clsArbeitBereich

Dim SonderPrDB As Database
Dim SonderPrRec As Recordset
Dim SonderPrBookmarks() As Variant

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
Dim h$

KeinRowColChange% = True
Select Case NeuerModus%
    Case 0
        mnuDatei.Enabled = True
        mnuBearbeiten.Enabled = True
        mnuAnsicht.Enabled = True
        
        mnuBearbeitenInd(MENU_F2).Enabled = True
        mnuBearbeitenInd(MENU_F3).Enabled = False
        mnuBearbeitenInd(MENU_F4).Enabled = False
        mnuBearbeitenInd(MENU_F5).Enabled = True
        mnuBearbeitenInd(MENU_F6).Enabled = True 'false
        mnuBearbeitenInd(MENU_F7).Enabled = False
        mnuBearbeitenInd(MENU_F8).Enabled = False
        mnuBearbeitenInd(MENU_F9).Enabled = True
        mnuBearbeitenInd(MENU_SF2).Enabled = False
        mnuBearbeitenInd(MENU_SF3).Enabled = True
        mnuBearbeitenInd(MENU_SF4).Enabled = True
        mnuBearbeitenInd(MENU_SF5).Enabled = False
        mnuBearbeitenInd(MENU_SF6).Enabled = False
        mnuBearbeitenInd(MENU_SF7).Enabled = False
        mnuBearbeitenInd(MENU_SF8).Enabled = False
        
        mnuBearbeitenLayout.Checked = False
        
        cmdOk(0).Default = True
        cmdEsc(0).Cancel = True
        
        flxarbeit(0).SelectionMode = flexSelectionByRow
        flxarbeit(0).col = 0
        flxarbeit(0).ColSel = flxarbeit(0).Cols - 1
        
        flxarbeit(0).BackColorSel = vbHighlight
        flxInfo(0).BackColorSel = vbHighlight
        flxInfo(0).Enabled = False
        
        h$ = Me.Caption
        ind% = InStr(h$, " (EDITIER-MODUS)")
        If (ind% > 0) Then h$ = Left$(h$, ind% - 1)
        Me.Caption = h$
        
    Case 1
        mnuDatei.Enabled = False
        mnuBearbeiten.Enabled = True
        mnuAnsicht.Enabled = False
        
        mnuBearbeitenInd(MENU_F2).Enabled = True
        mnuBearbeitenInd(MENU_F3).Enabled = True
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
        
        flxarbeit(0).SelectionMode = flexSelectionFree
        flxarbeit(0).col = flxarbeit(0).Cols - 1
        flxarbeit(0).ColSel = flxarbeit(0).col
        
        flxarbeit(0).BackColorSel = vbMagenta
        
        With flxInfo(0)
            .BackColorSel = vbMagenta
            .row = 0
            .col = 1
            .Enabled = True
            .SetFocus
        End With
        
        h$ = Me.Caption
        Me.Caption = h$ + " (EDITIER-MODUS)"

End Select
KeinRowColChange% = False

For i% = 0 To 7
    cmdToolbar(i% + 1).Enabled = mnuBearbeitenInd(i%).Enabled
Next i%
For i% = 8 To 15
    cmdToolbar(i% + 1).Enabled = mnuBearbeitenInd(i% + 1).Enabled
Next i%
    
ProgrammModus% = NeuerModus%

Call DefErrPop
End Sub

Private Sub cmdDatei_Click(Index As Integer)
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

If (Index = 0) Then
    StammdatenModus% = Index
    Caption = "SonderPreise"
End If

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
Dim i%, j%, h$

If (ProgrammModus% = 1) Then
Else
    Unload Me
End If

Call DefErrPop
End Sub

Private Sub cmdOk_Click(Index As Integer)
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
            Call AuswahlKurzInfo
        End If
    End If
ElseIf (ActiveControl.Name = flxarbeit(0).Name) Then
    Call EditSatz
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
    Me.WindowState = vbMinimized
ElseIf (Index <= 8) Then
    Call mnuBearbeitenInd_Click(Index - 1)
ElseIf (Index <= 16) Then
    Call mnuBearbeitenInd_Click(Index)
ElseIf (Index = 19) Then
'    Call mnuBeenden_Click
End If

Call DefErrPop
End Sub

Private Sub flxarbeit_DblClick(Index As Integer)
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
Private Sub flxarbeit_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("flxarbeit_KeyPress")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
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
Dim iBookmark As Variant

If (KeyCode = vbKeyDelete) Then
    With flxarbeit(0)
        EditRow% = .row
        EditCol% = .col
            
        .TextMatrix(EditRow%, EditCol%) = ""
        
        rInd% = xVal(.TextMatrix(EditRow%, .Cols - 2))
        SonderPrRec.Bookmark = SonderPrBookmarks(rInd%)
        
        SonderPrRec.Edit
        If (EditCol% = 5) Then
            SonderPrRec!GültigAb = CDate("01.01.00")
        ElseIf (EditCol% = 6) Then
            SonderPrRec!GültigBis = CDate("01.01.00")
        ElseIf (EditCol% = 7) Then
            SonderPrRec!AuswahlKz = " "
        ElseIf (EditCol% = 8) Then
            SonderPrRec!SonderPreis = 0
        End If
        SonderPrRec.Update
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
    
If (picToolTip.Visible = True) Then
    picToolTip.Visible = False
End If

'If ((flxarbeit(0).Visible = True) And (KeinRowColChange% = False)) Then
If (KeinRowColChange% = False) And (HochfahrenAktiv% = False) And (flxarbeit(0).Redraw) Then
    Call AuswahlKurzInfo
    flxInfo(0).row = 0
    flxInfo(0).col = 0
End If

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

cmdOk(0).Value = True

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
Dim i%, j%, erg%, MaxWi%, MaxWi2%, wi%, spBreite%, val2%, x%, x2%
Dim xpos%, iLief%(1), iRows%, ind%
Dim l&, val1&
Dim dVal#
Dim h$, h2$(1)
Dim c As Control

HochfahrenAktiv% = True

Width = Screen.Width - (500 * wpara.BildFaktor)
Height = Screen.Height - (1000 * wpara.BildFaktor)
Top = (Screen.Height - Height) / 2
Left = (Screen.Width - Width) / 2

'Me.Height = wpara.WorkAreaHeight
Me.WindowState = vbMaximized

INI_DATEI = CurDir + "\winop.ini"
   
With picSave
    .Left = 0
    .Top = 0
    .Width = ScaleWidth
    .Height = ScaleHeight
    .ZOrder 0
    .Visible = True
End With

Call wpara.InitEndSub(Me)
Set opToolbar = New clsToolbar
Call opToolbar.InitToolbar(Me, INI_DATEI, INI_SECTION)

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


HochfahrenAktiv% = False
picBack(0).Visible = True

lblAnzahl(0).Caption = "Anzahl Preise"

tmrStart.Enabled = True

'tabStammdaten.Tab = 0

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
Dim i%, j%, spBreite%
Dim sp&

With flxarbeit(0)
    Font.Bold = True
    .ColWidth(0) = TextWidth(String(7, "9"))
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

Public Sub AuswahlKurzInfo()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("AuswahlKurzInfo")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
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
    Call ZeigeInfoZusatz(pzn$)
End If

FabsErrf% = ass.IndexSearch(0, pzn$, FabsRecno&)
If (FabsErrf% = 0) Then
    mnuBearbeitenInd(MENU_SF5).Enabled = True
Else
    mnuBearbeitenInd(MENU_SF5).Enabled = False
End If
cmdToolbar(12).Enabled = mnuBearbeitenInd(MENU_SF5).Enabled

Call DefErrPop
End Sub

Sub ZeigeInfoBereichAdd(Index%)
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
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Dim i%, erg%, row%, col%, ind%, iAusr%, bm%, IstNeu%, KpKalk%
Dim bmo!
Dim l&
Dim pzn$, txt$, mErg$, h$

Select Case Index
    Case MENU_F2
        If (ProgrammModus% = 1) Then
            If (ActiveControl.Name = flxInfo(0).Name) Then
                Call InfoMain.InsertInfoBelegung(flxInfo(0).row)
                opBereich.InfoAnzZeilen = InfoMain.AnzInfoZeilen
                Call opBereich.RefreshBereich
                Call AuswahlKurzInfo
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
                Call AuswahlKurzInfo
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
        LagerBew.OpenDatei
        frmLagerBew.Show 1
        LagerBew.CloseDatei
    
    Case MENU_SF5
        With flxarbeit(0)
            pzn$ = .TextMatrix(.row, 0)
        End With
        Call ZeigeStatistik(pzn$)
        
    Case MENU_SF6, MENU_SF7, MENU_SF8
        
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

Private Sub mnuDateiInd_Click(Index As Integer)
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

cmdDatei(Index).Value = True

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
        Call AuswahlKurzInfo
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

Call OpenCreateDBs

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
            
            rInd% = xVal(.TextMatrix(EditRow%, .Cols - 2))
            SonderPrRec.Bookmark = SonderPrBookmarks(rInd%)
            SonderPrRec.Edit
            If (EditCol% = 5) Then
                iDat% = iDate(EditTxt$)
                If (iDat% > 0) Then
                    SonderPrRec!GültigAb = dDatum(iDat%)
                Else
                    SonderPrRec!GültigAb = 0
                End If
            ElseIf (EditCol% = 6) Then
                iDat% = iDate(EditTxt$)
                If (iDat% > 0) Then
                    SonderPrRec!GültigBis = dDatum(iDat%)
                Else
                    SonderPrRec!GültigBis = 0
                End If
            ElseIf (EditCol% = 7) Then
'                If (EditTxt$ = "") Then
'                    EditTxt$ = " "
'                End If
                SonderPrRec!AuswahlKz = EditTxt$
            ElseIf (EditCol% = 8) Then
                SonderPrRec!SonderPreis = xVal(EditTxt$) * 100!
            End If
            SonderPrRec.Update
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
    .TypStr = String$(8, "9")
    .Ausrichtung = "L"
End With
With DruckSpalte(1)
    .Titel = "Artikel"
    .TypStr = String$(28, "X")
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

    erg% = artstat.StatistikRechnen(pzn$)
    If (erg%) Then
        AltJahr& = -1
        j% = 0
        For i% = 0 To 12
            Termin& = artstat.Anfang - i% - 1
            jahr& = (Termin& - 1) \ 12
            monat% = Termin& - jahr& * 12
            If (AltJahr& <> jahr&) Then
                .TextMatrix(0, j%) = Str$(jahr&)
                iWert! = artstat.JahresWert(jahr&)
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
            
            iWert! = artstat.MonatsWert(i% + 1)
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

Function OpenCreateDBs%()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("OpenCreateDBs")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
Select Case DefErrAnswer(Err.Source, Err.Number, Err.Description, DefErrModul)
Case vbRetry
  Resume
Case vbIgnore
  Resume Next
End Select
End
DefErrEnd:
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Dim Td As TableDef
Dim Idx As Index
Dim Fld As Field
Dim IxFld As Field
Dim i%, ret%, dummy%, DbNeu%, DOS_SONDERPR%, iDat%
Dim dPreis#
Dim h$

ret% = True

DbNeu% = 0

On Error Resume Next
Err.Clear
Set SonderPrDB = OpenDatabase(SONDERPR_DB, False, False)
If Err.Number <> 0 Then
    DbNeu% = True

    On Error GoTo DefErr
    If Dir(SONDERPR_DB) <> "" Then Kill SONDERPR_DB
    Set SonderPrDB = CreateDatabase(SONDERPR_DB, dbLangGeneral)
    
    'Tabelle SonderPreise
    Set Td = SonderPrDB.CreateTableDef("SonderPreise")
    
    Set Fld = Td.CreateField("Pzn", dbText)
    Fld.AllowZeroLength = False
    Fld.Size = 7
    Td.Fields.Append Fld
    
'    Set Fld = Td.CreateField("Kurz", dbText)
'    Fld.AllowZeroLength = False
'    Fld.Size = 28
'    Td.Fields.Append Fld
'
'    Set Fld = Td.CreateField("Menge", dbText)
'    Fld.AllowZeroLength = False
'    Fld.Size = 5
'    Td.Fields.Append Fld
'
'    Set Fld = Td.CreateField("Einheit", dbText)
'    Fld.AllowZeroLength = False
'    Fld.Size = 2
'    Td.Fields.Append Fld
    
    Set Fld = Td.CreateField("GültigAb", dbDate)
    Td.Fields.Append Fld
    
    Set Fld = Td.CreateField("GültigBis", dbDate)
    Td.Fields.Append Fld
    
    Set Fld = Td.CreateField("AuswahlKz", dbText)
    Fld.AllowZeroLength = False
    Fld.Size = 20
    Td.Fields.Append Fld
    
    Set Fld = Td.CreateField("SonderPreis", dbLong)
    Td.Fields.Append Fld
    
    Set Fld = Td.CreateField("Gelöscht", dbBoolean)
    Td.Fields.Append Fld
    
    
    ' Indizes für SonderPreise
    Set Idx = Td.CreateIndex()
    Idx.Name = "PZN"
    Idx.Primary = True
    Idx.Unique = False
    Set IxFld = Idx.CreateField("Pzn")
    Idx.Fields.Append IxFld
    Td.Indexes.Append Idx
    
    Set Idx = Td.CreateIndex()
    Idx.Name = "Gelöscht"
    Idx.Primary = False
    Idx.Unique = False
    Set IxFld = Idx.CreateField("Gelöscht")
    Idx.Fields.Append IxFld
    Td.Indexes.Append Idx
    
    SonderPrDB.TableDefs.Append Td
    
    SonderPrDB.Close
    Set SonderPrDB = OpenDatabase(SONDERPR_DB, False, False)
End If
Set SonderPrRec = SonderPrDB.OpenRecordset("SonderPreise", dbOpenTable)
 
On Error GoTo DefErr

If (DbNeu%) Then
    h$ = "sonderpr.dat"
    If (Dir(h$) <> "") Then
        DOS_SONDERPR% = FileOpen(h$, "R")
        Do
            If (EOF(DOS_SONDERPR%)) Then
                Exit Do
            End If
            
            Get #DOS_SONDERPR%, , DosSonderPr
            
            With DosSonderPr
                If (xVal(.pzn) > 0) Then
                    dPreis# = .Preis
        '            Call DxToIEEEd(dPreis#)
                    If (dPreis# > 0) Then
                        SonderPrRec.AddNew
                        
                        SonderPrRec!pzn = .pzn
                        SonderPrRec!AuswahlKz = .Auswahl
                        
                        SonderPrRec!SonderPreis = dPreis# * 100&
                        
                        iDat% = CVDat(.abDat)
                        If (iDat% > 0) Then
                            SonderPrRec!GültigAb = dDatum(iDat%)
                        End If
                        
                        iDat% = CVDat(.bisDat)
                        If (iDat% > 0) Then
                            SonderPrRec!GültigBis = dDatum(iDat%)
                        End If
                
                        SonderPrRec.Update
                    End If
                End If
            End With
            
        Loop
        Close #DOS_SONDERPR%
    End If
Else
    SQLStr$ = "DELETE * FROM SONDERPREISE WHERE GELÖSCHT OR SONDERPREIS=0"
    SonderPrDB.Execute (SQLStr$)
End If

OpenCreateDBs% = ret%

Call DefErrPop
End Function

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
Dim sRec As Recordset

lAnz& = 0

Set SonderPrRec = SonderPrDB.OpenRecordset("SonderPreise", dbOpenTable)
SonderPrRec.Index = "Pzn"

With flxarbeit(0)
    .Redraw = False
    .Rows = .FixedRows
    If (SonderPrRec.RecordCount > 0) Then
        SonderPrRec.MoveLast
'        lAnz& = SonderPrRec.RecordCount
'
'        lAnz& = 0
'        lAnz& = SonderPrDB.TableDefs("SonderPreise").RecordCount
        
        lAnz& = 0
        Set sRec = SonderPrDB.OpenRecordset("SELECT COUNT(*) AS Anz FROM SonderPreise")
        If (sRec.RecordCount > 0) Then
            lAnz& = sRec!anz
        End If

        ReDim SonderPrBookmarks(lAnz&)
        
        SonderPrRec.MoveFirst
        l& = 1
        Do
            If (SonderPrRec.EOF) Then
                Exit Do
            End If
            
            pzn$ = SonderPrRec!pzn
            
            h$ = pzn$
            
            FabsErrf% = ast.IndexSearch(0, pzn$, FabsRecno&)
            If (FabsErrf% = 0) Then
                ast.GetRecord (FabsRecno& + 1)
            Else
                SQLStr$ = "SELECT * FROM TAXE WHERE PZN = " + pzn$
                Set TaxeRec = TaxeDB.OpenRecordset(SQLStr$)
                If (TaxeRec.EOF = False) Then
                    FabsErrf = 0
                    Call Taxe2ast(pzn$)
                End If
            End If
    
            If (FabsErrf% = 0) Then
                h$ = h$ + vbTab + ast.kurz
                h$ = h$ + vbTab + ast.meng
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
            h$ = h$ + vbTab + Format(SonderPrRec!SonderPreis / 100!, "0.00")
            h$ = h$ + vbTab + Format(l&, "0")
            .AddItem h$
            
            SonderPrBookmarks(l&) = SonderPrRec.Bookmark
            l& = l& + 1
            
            bGelöscht = SonderPrRec!Gelöscht
            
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

lblAnzahlWert(0).Caption = Format(lAnz&, "0")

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
Dim lAnz&
Dim h$, pzn$, txt$, sErg$

sErg$ = Matchcode(0, pzn$, txt$, False, True, True)
If (sErg$ <> "") Then
    SonderPrRec.AddNew
    
    SonderPrRec!pzn = pzn$
    SonderPrRec!AuswahlKz = " "
    SonderPrRec!GültigAb = CDate("01.01.00")
    SonderPrRec!GültigBis = CDate("01.01.00")
    SonderPrRec!SonderPreis = 0
    
    SonderPrRec.Update
    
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
Dim EditRow%, EditCol%, rInd%
Dim h$, pzn$, txt$, sErg$

With flxarbeit(0)
    EditRow% = .row
    EditCol% = .col
        
    rInd% = xVal(.TextMatrix(EditRow%, .Cols - 2))
    SonderPrRec.Bookmark = SonderPrBookmarks(rInd%)
    
    SonderPrRec.Edit
    bGelöscht = Not (SonderPrRec!Gelöscht)
    SonderPrRec!Gelöscht = bGelöscht
    SonderPrRec.Update
    
    .Redraw = False
    .FillStyle = flexFillRepeat
    .col = 0
    .RowSel = .row
    .ColSel = .Cols - 1
    .CellFontItalic = bGelöscht
    
    .col = .FixedCols
    .RowSel = .row
    .ColSel = .Cols - 1
    If (bGelöscht) Then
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

