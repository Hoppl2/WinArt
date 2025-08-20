VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{6B7E6392-850A-101B-AFC0-4210102A8DA7}#1.3#0"; "COMCTL32.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Object = "{FE0065C0-1B7B-11CF-9D53-00AA003C9CB6}#1.1#0"; "COMCT232.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Begin VB.Form frmArtStamm 
   Caption         =   "Matchcode - Auswahl"
   ClientHeight    =   7890
   ClientLeft      =   -645
   ClientTop       =   1500
   ClientWidth     =   11655
   Icon            =   "ArtStamm.frx":0000
   KeyPreview      =   -1  'True
   ScaleHeight     =   7890
   ScaleWidth      =   11655
   Begin VB.ListBox lstMerkzettel 
      Height          =   255
      Left            =   1680
      Sorted          =   -1  'True
      TabIndex        =   221
      Top             =   0
      Visible         =   0   'False
      Width           =   855
   End
   Begin MSComDlg.CommonDialog dlg 
      Left            =   5520
      Top             =   -120
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.CommandButton cmdDatei 
      Height          =   375
      Index           =   0
      Left            =   9360
      TabIndex        =   162
      TabStop         =   0   'False
      Top             =   0
      Width           =   735
   End
   Begin VB.PictureBox picQuittieren 
      Appearance      =   0  '2D
      AutoRedraw      =   -1  'True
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
      Left            =   8280
      ScaleHeight     =   465
      ScaleWidth      =   825
      TabIndex        =   138
      TabStop         =   0   'False
      Top             =   0
      Visible         =   0   'False
      Width           =   855
   End
   Begin VB.PictureBox picAnimationBack 
      Appearance      =   0  '2D
      BackColor       =   &H80000018&
      ForeColor       =   &H80000008&
      Height          =   2040
      Left            =   2280
      ScaleHeight     =   2010
      ScaleWidth      =   4065
      TabIndex        =   104
      Top             =   1320
      Visible         =   0   'False
      Width           =   4095
      Begin ComCtl2.Animation aniAnimation 
         Height          =   1095
         Left            =   2280
         TabIndex        =   105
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
         TabIndex        =   106
         Top             =   180
         Width           =   5355
      End
   End
   Begin VB.ListBox lstSortierung 
      Height          =   255
      Left            =   2760
      Sorted          =   -1  'True
      TabIndex        =   77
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
      TabIndex        =   76
      Top             =   120
      Visible         =   0   'False
      Width           =   855
   End
   Begin VB.PictureBox picSave 
      Height          =   1095
      Left            =   10680
      ScaleHeight     =   1035
      ScaleWidth      =   915
      TabIndex        =   75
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
      TabIndex        =   73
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
         TabIndex        =   74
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
      TabIndex        =   70
      TabStop         =   0   'False
      Top             =   360
      Width           =   14775
      Begin VB.TextBox txtHeader 
         Height          =   375
         Index           =   0
         Left            =   0
         TabIndex        =   117
         Top             =   0
         Width           =   1095
      End
      Begin VB.TextBox txtHeader 
         Height          =   375
         Index           =   1
         Left            =   1200
         TabIndex        =   118
         Top             =   0
         Width           =   1095
      End
      Begin VB.TextBox txtHeader 
         Height          =   375
         Index           =   2
         Left            =   2520
         TabIndex        =   119
         Top             =   0
         Width           =   855
      End
      Begin VB.TextBox txtHeader 
         Height          =   375
         Index           =   3
         Left            =   3600
         TabIndex        =   120
         Top             =   0
         Width           =   615
      End
      Begin VB.TextBox txtAuswahl 
         Height          =   375
         Index           =   0
         Left            =   8760
         TabIndex        =   1
         Top             =   6840
         Width           =   1575
      End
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
         TabIndex        =   68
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
         TabIndex        =   69
         TabStop         =   0   'False
         Top             =   5280
         Width           =   1200
      End
      Begin MSFlexGridLib.MSFlexGrid flxInfoZusatz 
         Height          =   420
         Index           =   0
         Left            =   9960
         TabIndex        =   78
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
         TabIndex        =   67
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
         TabIndex        =   79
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
         SelectionMode   =   1
      End
      Begin TabDlg.SSTab tabStammdaten 
         Height          =   7485
         Left            =   0
         TabIndex        =   2
         Top             =   360
         Width           =   10740
         _ExtentX        =   18944
         _ExtentY        =   13203
         _Version        =   393216
         Style           =   1
         Tabs            =   7
         TabsPerRow      =   7
         TabHeight       =   520
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         TabCaption(0)   =   "&1 - Allgemein"
         TabPicture(0)   =   "ArtStamm.frx":014A
         Tab(0).ControlEnabled=   -1  'True
         Tab(0).Control(0)=   "fmeStammdaten(0)"
         Tab(0).Control(0).Enabled=   0   'False
         Tab(0).ControlCount=   1
         TabCaption(1)   =   "&2 - Preise"
         TabPicture(1)   =   "ArtStamm.frx":0166
         Tab(1).ControlEnabled=   0   'False
         Tab(1).Control(0)=   "fmeStammdaten(1)"
         Tab(1).ControlCount=   1
         TabCaption(2)   =   "&3 - Lagerdaten"
         TabPicture(2)   =   "ArtStamm.frx":0182
         Tab(2).ControlEnabled=   0   'False
         Tab(2).Control(0)=   "fmeStammdaten(2)"
         Tab(2).Control(1)=   "tmrArtStammdaten"
         Tab(2).ControlCount=   2
         TabCaption(3)   =   "&4 - Abgabedaten"
         TabPicture(3)   =   "ArtStamm.frx":019E
         Tab(3).ControlEnabled=   0   'False
         Tab(3).Control(0)=   "fmeStammdaten(3)"
         Tab(3).ControlCount=   1
         TabCaption(4)   =   "&5 - PhCare"
         TabPicture(4)   =   "ArtStamm.frx":01BA
         Tab(4).ControlEnabled=   0   'False
         Tab(4).Control(0)=   "fmeStammdaten(4)"
         Tab(4).ControlCount=   1
         TabCaption(5)   =   "&6 - VkLager"
         TabPicture(5)   =   "ArtStamm.frx":01D6
         Tab(5).ControlEnabled=   0   'False
         Tab(5).Control(0)=   "fmeStammdaten(5)"
         Tab(5).ControlCount=   1
         TabCaption(6)   =   "&7 - Hilfstaxe"
         TabPicture(6)   =   "ArtStamm.frx":01F2
         Tab(6).ControlEnabled=   0   'False
         Tab(6).Control(0)=   "fmeStammdaten(6)"
         Tab(6).ControlCount=   1
         Begin VB.Frame fmeStammdaten 
            Caption         =   "Frame1"
            Height          =   6735
            Index           =   6
            Left            =   -74640
            TabIndex        =   163
            Top             =   480
            Width           =   9855
            Begin VB.TextBox txtStammdaten7 
               Alignment       =   1  'Rechts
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
               Index           =   25
               Left            =   8520
               TabIndex        =   214
               Text            =   "999"
               ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
               Top             =   6480
               Width           =   375
            End
            Begin VB.TextBox txtStammdaten7 
               Alignment       =   1  'Rechts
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
               Index           =   24
               Left            =   8520
               TabIndex        =   212
               Text            =   "999"
               ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
               Top             =   6000
               Width           =   375
            End
            Begin VB.TextBox txtStammdaten7 
               Alignment       =   1  'Rechts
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
               Index           =   23
               Left            =   8520
               TabIndex        =   210
               Text            =   "999"
               ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
               Top             =   5520
               Width           =   375
            End
            Begin VB.TextBox txtStammdaten7 
               Alignment       =   1  'Rechts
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
               Index           =   22
               Left            =   8640
               TabIndex        =   208
               Text            =   "999"
               ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
               Top             =   5040
               Width           =   375
            End
            Begin VB.TextBox txtStammdaten7 
               Alignment       =   1  'Rechts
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
               Index           =   21
               Left            =   8640
               TabIndex        =   206
               Text            =   "999"
               ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
               Top             =   4560
               Width           =   375
            End
            Begin VB.TextBox txtStammdaten7 
               Alignment       =   1  'Rechts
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
               Index           =   20
               Left            =   8640
               TabIndex        =   204
               Text            =   "999"
               ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
               Top             =   4080
               Width           =   375
            End
            Begin VB.TextBox txtStammdaten7 
               Alignment       =   1  'Rechts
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
               Index           =   19
               Left            =   8640
               TabIndex        =   202
               Text            =   "999"
               ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
               Top             =   3600
               Width           =   375
            End
            Begin VB.TextBox txtStammdaten7 
               Alignment       =   1  'Rechts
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
               Index           =   18
               Left            =   8640
               TabIndex        =   200
               Text            =   "999"
               ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
               Top             =   3240
               Width           =   375
            End
            Begin VB.TextBox txtStammdaten7 
               Alignment       =   1  'Rechts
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
               Index           =   17
               Left            =   8520
               TabIndex        =   198
               Text            =   "999"
               ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
               Top             =   2760
               Width           =   375
            End
            Begin VB.TextBox txtStammdaten7 
               Alignment       =   1  'Rechts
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
               Index           =   16
               Left            =   8520
               TabIndex        =   196
               Text            =   "999"
               ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
               Top             =   2280
               Width           =   375
            End
            Begin VB.TextBox txtStammdaten7 
               Alignment       =   1  'Rechts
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
               Index           =   15
               Left            =   8520
               TabIndex        =   194
               Text            =   "999"
               ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
               Top             =   1800
               Width           =   375
            End
            Begin VB.TextBox txtStammdaten7 
               Alignment       =   1  'Rechts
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
               Index           =   14
               Left            =   8520
               TabIndex        =   192
               Text            =   "999"
               ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
               Top             =   1320
               Width           =   375
            End
            Begin VB.TextBox txtStammdaten7 
               Alignment       =   1  'Rechts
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
               Index           =   13
               Left            =   8640
               TabIndex        =   190
               Text            =   "999"
               ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
               Top             =   840
               Width           =   375
            End
            Begin VB.TextBox txtStammdaten7 
               Alignment       =   1  'Rechts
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
               Index           =   12
               Left            =   8520
               TabIndex        =   188
               Text            =   "999"
               ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
               Top             =   360
               Width           =   375
            End
            Begin VB.TextBox txtStammdaten7 
               Alignment       =   1  'Rechts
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
               Index           =   11
               Left            =   3120
               TabIndex        =   186
               Text            =   "999"
               ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
               Top             =   6000
               Width           =   375
            End
            Begin VB.TextBox txtStammdaten7 
               Alignment       =   1  'Rechts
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
               Index           =   10
               Left            =   3120
               TabIndex        =   184
               Text            =   "999"
               ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
               Top             =   5520
               Width           =   375
            End
            Begin VB.TextBox txtStammdaten7 
               Alignment       =   1  'Rechts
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
               Index           =   9
               Left            =   3120
               TabIndex        =   182
               Text            =   "999"
               ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
               Top             =   5160
               Width           =   375
            End
            Begin VB.TextBox txtStammdaten7 
               Alignment       =   1  'Rechts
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
               Index           =   8
               Left            =   3120
               TabIndex        =   180
               Text            =   "999"
               ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
               Top             =   4800
               Width           =   375
            End
            Begin VB.TextBox txtStammdaten7 
               Alignment       =   1  'Rechts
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
               Index           =   7
               Left            =   3120
               TabIndex        =   178
               Text            =   "999"
               ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
               Top             =   4380
               Width           =   375
            End
            Begin VB.ComboBox cboStammdaten7 
               Height          =   315
               Index           =   0
               Left            =   3600
               Style           =   2  'Dropdown-Liste
               TabIndex        =   176
               Top             =   3840
               Width           =   1935
            End
            Begin VB.TextBox txtStammdaten7 
               Alignment       =   1  'Rechts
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
               Index           =   3
               Left            =   3120
               TabIndex        =   217
               Text            =   "999"
               ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
               Top             =   1800
               Width           =   375
            End
            Begin VB.Frame fmeSenkrecht 
               Caption         =   "Frame1"
               Height          =   1935
               Index           =   6
               Left            =   4320
               TabIndex        =   216
               Top             =   720
               Width           =   615
            End
            Begin VB.TextBox txtStammdaten7 
               Alignment       =   1  'Rechts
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
               Index           =   6
               Left            =   3120
               TabIndex        =   175
               Text            =   "999"
               ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
               Top             =   3780
               Width           =   375
            End
            Begin VB.TextBox txtStammdaten7 
               Alignment       =   1  'Rechts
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
               Index           =   5
               Left            =   3120
               TabIndex        =   173
               Text            =   "999"
               ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
               Top             =   2820
               Width           =   375
            End
            Begin VB.TextBox txtStammdaten7 
               Alignment       =   1  'Rechts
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
               Index           =   4
               Left            =   3120
               TabIndex        =   171
               Text            =   "999"
               ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
               Top             =   2220
               Width           =   375
            End
            Begin VB.TextBox txtStammdaten7 
               Alignment       =   1  'Rechts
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
               Index           =   0
               Left            =   3120
               TabIndex        =   165
               Text            =   "999"
               ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
               Top             =   480
               Width           =   375
            End
            Begin VB.TextBox txtStammdaten7 
               Alignment       =   1  'Rechts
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
               Index           =   1
               Left            =   3120
               TabIndex        =   167
               Text            =   "999"
               ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
               Top             =   960
               Width           =   375
            End
            Begin VB.TextBox txtStammdaten7 
               Alignment       =   1  'Rechts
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
               Index           =   2
               Left            =   3120
               TabIndex        =   169
               Text            =   "999"
               ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
               Top             =   1380
               Width           =   375
            End
            Begin VB.Label lblStammdaten7 
               Caption         =   "&Gruppe(Punkt)"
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
               Index           =   25
               Left            =   5880
               TabIndex        =   213
               Top             =   6480
               Width           =   2295
            End
            Begin VB.Label lblStammdaten7 
               Caption         =   "&AbgrenzungsVO"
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
               Index           =   24
               Left            =   5880
               TabIndex        =   211
               Top             =   6000
               Width           =   2295
            End
            Begin VB.Label lblStammdaten7 
               Caption         =   "&Alkohol"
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
               Index           =   23
               Left            =   5880
               TabIndex        =   209
               Top             =   5520
               Width           =   2295
            End
            Begin VB.Label lblStammdaten7 
               Caption         =   "&Lager2"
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
               Index           =   22
               Left            =   6000
               TabIndex        =   207
               Top             =   5040
               Width           =   2295
            End
            Begin VB.Label lblStammdaten7 
               Caption         =   "&Lager1"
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
               Index           =   21
               Left            =   6000
               TabIndex        =   205
               Top             =   4560
               Width           =   2295
            End
            Begin VB.Label lblStammdaten7 
               Caption         =   "&Status"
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
               Index           =   20
               Left            =   6000
               TabIndex        =   203
               Top             =   4080
               Width           =   2295
            End
            Begin VB.Label lblStammdaten7 
               Caption         =   "&Galenisch"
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
               Left            =   6000
               TabIndex        =   201
               Top             =   3600
               Width           =   2295
            End
            Begin VB.Label lblStammdaten7 
               Caption         =   "&Veterinär"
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
               Left            =   6000
               TabIndex        =   199
               Top             =   3240
               Width           =   2295
            End
            Begin VB.Label lblStammdaten7 
               Caption         =   "&Suchtgift"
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
               Left            =   5880
               TabIndex        =   197
               Top             =   2760
               Width           =   2295
            End
            Begin VB.Label lblStammdaten7 
               Caption         =   "&Aufbew.Frist"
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
               Left            =   5880
               TabIndex        =   195
               Top             =   2280
               Width           =   2295
            End
            Begin VB.Label lblStammdaten7 
               Caption         =   "&Cave"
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
               Left            =   5880
               TabIndex        =   193
               Top             =   1800
               Width           =   2295
            End
            Begin VB.Label lblStammdaten7 
               Caption         =   "&Separ.Venenum"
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
               Left            =   5880
               TabIndex        =   191
               Top             =   1320
               Width           =   2295
            End
            Begin VB.Label lblStammdaten7 
               Caption         =   "&Lichtschutz"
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
               Left            =   6000
               TabIndex        =   189
               Top             =   840
               Width           =   2295
            End
            Begin VB.Label lblStammdaten7 
               Caption         =   "&Arzneibuch"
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
               Left            =   5880
               TabIndex        =   187
               Top             =   360
               Width           =   2295
            End
            Begin VB.Label lblStammdaten7 
               Caption         =   "&Warengruppe"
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
               Left            =   360
               TabIndex        =   185
               Top             =   5880
               Width           =   2295
            End
            Begin VB.Label lblStammdaten7 
               Caption         =   "&Kassen-Zeichen"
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
               Left            =   360
               TabIndex        =   183
               Top             =   5400
               Width           =   2175
            End
            Begin VB.Label lblStammdaten7 
               Caption         =   "&Rezept-Zeichen"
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
               Left            =   360
               TabIndex        =   181
               Top             =   5040
               Width           =   2055
            End
            Begin VB.Label lblStammdaten7 
               Caption         =   "&Gültig"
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
               Left            =   360
               TabIndex        =   179
               Top             =   4680
               Width           =   1215
            End
            Begin VB.Label lblStammdaten7 
               Caption         =   "&Status"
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
               Left            =   360
               TabIndex        =   177
               Top             =   4320
               Width           =   1215
            End
            Begin VB.Label lblStammdatenZusatz7 
               Caption         =   "(Für Erwachsene keine Erstattung)"
               Height          =   375
               Index           =   0
               Left            =   3720
               TabIndex        =   219
               Top             =   2760
               Width           =   2415
            End
            Begin VB.Label lblStammdaten7 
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
               Left            =   480
               TabIndex        =   218
               Top             =   1800
               Width           =   1695
            End
            Begin VB.Label lblStammdaten7 
               Caption         =   "&USt"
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
               Left            =   360
               TabIndex        =   174
               Top             =   3720
               Width           =   1215
            End
            Begin VB.Label lblStammdaten7 
               Caption         =   "&Mindest-Ansatz"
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
               Left            =   360
               TabIndex        =   172
               Top             =   2760
               Width           =   1935
            End
            Begin VB.Label lblStammdaten7 
               Caption         =   "&Gewichts-Stufe"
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
               Left            =   360
               TabIndex        =   170
               Top             =   2160
               Width           =   1935
            End
            Begin VB.Label lblStammdaten7 
               Caption         =   "&AEP / kg"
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
               Left            =   360
               TabIndex        =   164
               Top             =   480
               Width           =   2175
            End
            Begin VB.Label lblStammdaten7 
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
               Left            =   360
               TabIndex        =   166
               Top             =   960
               Width           =   2295
            End
            Begin VB.Label lblStammdaten7 
               Caption         =   "&Taxansatz"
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
               Left            =   360
               TabIndex        =   168
               Top             =   1320
               Width           =   1455
            End
            Begin VB.Label lblSection7 
               Caption         =   "Label1"
               Height          =   255
               Index           =   0
               Left            =   4680
               TabIndex        =   215
               Top             =   6240
               Width           =   2175
            End
         End
         Begin VB.Frame fmeStammdaten 
            Caption         =   "Frame1"
            Height          =   6735
            Index           =   5
            Left            =   -74760
            TabIndex        =   151
            Top             =   480
            Width           =   9855
            Begin MSFlexGridLib.MSFlexGrid flxStammdaten6 
               Height          =   1215
               Index           =   0
               Left            =   1440
               TabIndex        =   154
               Top             =   1200
               Width           =   1455
               _ExtentX        =   2566
               _ExtentY        =   2143
               _Version        =   393216
            End
            Begin MSFlexGridLib.MSFlexGrid flxStammdaten6 
               Height          =   1215
               Index           =   1
               Left            =   1320
               TabIndex        =   156
               Top             =   3720
               Width           =   1455
               _ExtentX        =   2566
               _ExtentY        =   2143
               _Version        =   393216
            End
            Begin VB.Label lblSection6 
               Caption         =   "Label1"
               Height          =   255
               Index           =   1
               Left            =   360
               TabIndex        =   155
               Top             =   2880
               Width           =   2175
            End
            Begin VB.Label lblSection6 
               Caption         =   "Label1"
               Height          =   255
               Index           =   0
               Left            =   480
               TabIndex        =   152
               Top             =   360
               Width           =   2175
            End
         End
         Begin VB.Frame fmeStammdaten 
            Caption         =   "Frame1"
            Height          =   6735
            Index           =   3
            Left            =   -75000
            TabIndex        =   146
            Top             =   600
            Width           =   9855
            Begin MSFlexGridLib.MSFlexGrid flxStammdaten4 
               Height          =   1215
               Index           =   0
               Left            =   720
               TabIndex        =   157
               Top             =   1560
               Width           =   1455
               _ExtentX        =   2566
               _ExtentY        =   2143
               _Version        =   393216
               Rows            =   0
               FixedRows       =   0
            End
            Begin MSFlexGridLib.MSFlexGrid flxStammdaten4 
               Height          =   1215
               Index           =   1
               Left            =   2760
               TabIndex        =   159
               Top             =   1560
               Width           =   1455
               _ExtentX        =   2566
               _ExtentY        =   2143
               _Version        =   393216
               Rows            =   0
               FixedRows       =   0
            End
            Begin MSFlexGridLib.MSFlexGrid flxStammdaten4 
               Height          =   1215
               Index           =   2
               Left            =   4800
               TabIndex        =   161
               Top             =   1560
               Width           =   1455
               _ExtentX        =   2566
               _ExtentY        =   2143
               _Version        =   393216
               Rows            =   0
               FixedRows       =   0
            End
            Begin VB.Label lblSection4 
               Caption         =   "Label1"
               Height          =   255
               Index           =   0
               Left            =   720
               TabIndex        =   153
               Top             =   960
               Width           =   2175
            End
            Begin VB.Label lblSection4 
               Caption         =   "Label1"
               Height          =   255
               Index           =   1
               Left            =   2760
               TabIndex        =   158
               Top             =   960
               Width           =   2175
            End
            Begin VB.Label lblSection4 
               Caption         =   "Label1"
               Height          =   255
               Index           =   2
               Left            =   4800
               TabIndex        =   160
               Top             =   960
               Width           =   2175
            End
         End
         Begin VB.Frame fmeStammdaten 
            Caption         =   "Frame1"
            Height          =   6735
            Index           =   4
            Left            =   -75000
            TabIndex        =   139
            Top             =   360
            Width           =   9855
            Begin VB.TextBox txtStammdaten5 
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
               Index           =   1
               Left            =   2880
               TabIndex        =   144
               Text            =   "999"
               ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
               Top             =   1440
               Width           =   375
            End
            Begin VB.TextBox txtStammdaten5 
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
               Index           =   0
               Left            =   2880
               TabIndex        =   142
               Text            =   "999"
               ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
               Top             =   960
               Width           =   375
            End
            Begin MSFlexGridLib.MSFlexGrid flxStammdaten5 
               Height          =   1215
               Index           =   0
               Left            =   600
               TabIndex        =   145
               Top             =   2160
               Width           =   6015
               _ExtentX        =   10610
               _ExtentY        =   2143
               _Version        =   393216
            End
            Begin VB.Label lblStammdaten5 
               Caption         =   "&Erfassungsmaske"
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
               Left            =   240
               TabIndex        =   143
               Top             =   1560
               Width           =   1695
            End
            Begin VB.Label lblSection5 
               Caption         =   "Label1"
               Height          =   255
               Index           =   0
               Left            =   4080
               TabIndex        =   140
               Top             =   360
               Width           =   2175
            End
            Begin VB.Label lblStammdaten5 
               Caption         =   "&Status"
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
               Left            =   360
               TabIndex        =   141
               Top             =   1080
               Width           =   1695
            End
         End
         Begin VB.Timer tmrArtStammdaten 
            Interval        =   100
            Left            =   -65160
            Top             =   1080
         End
         Begin VB.Frame fmeStammdaten 
            Caption         =   "Frame1"
            Height          =   6735
            Index           =   0
            Left            =   240
            TabIndex        =   81
            Top             =   480
            Width           =   9855
            Begin VB.TextBox txtStammdaten 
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
               Index           =   15
               Left            =   9240
               TabIndex        =   27
               Text            =   "999"
               ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
               Top             =   1560
               Width           =   375
            End
            Begin VB.TextBox txtStammdaten 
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
               Index           =   14
               Left            =   5520
               TabIndex        =   23
               Text            =   "999"
               ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
               Top             =   5880
               Width           =   375
            End
            Begin VB.TextBox txtStammdaten 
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
               Index           =   10
               Left            =   6720
               Locked          =   -1  'True
               TabIndex        =   25
               Text            =   "9999999"
               ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
               Top             =   840
               Width           =   1695
            End
            Begin MSFlexGridLib.MSFlexGrid flxStammdaten 
               Height          =   1215
               Index           =   0
               Left            =   8160
               TabIndex        =   113
               TabStop         =   0   'False
               Top             =   3360
               Width           =   1455
               _ExtentX        =   2566
               _ExtentY        =   2143
               _Version        =   393216
            End
            Begin VB.Frame fmeSenkrecht 
               Caption         =   "Frame1"
               Height          =   1935
               Index           =   0
               Left            =   2760
               TabIndex        =   107
               Top             =   3240
               Width           =   615
            End
            Begin VB.TextBox txtStammdaten 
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
               Index           =   13
               Left            =   4800
               TabIndex        =   33
               Text            =   "999"
               ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
               Top             =   5880
               Width           =   375
            End
            Begin VB.TextBox txtStammdaten 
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
               Index           =   11
               Left            =   4800
               TabIndex        =   29
               Text            =   "9999999"
               ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
               Top             =   4740
               Width           =   1935
            End
            Begin VB.TextBox txtStammdaten 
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
               Index           =   9
               Left            =   4920
               Locked          =   -1  'True
               TabIndex        =   22
               Text            =   "9999999"
               ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
               Top             =   4380
               Width           =   1695
            End
            Begin VB.TextBox txtStammdaten 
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
               Index           =   8
               Left            =   4800
               Locked          =   -1  'True
               TabIndex        =   20
               Text            =   "9999"
               ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
               Top             =   4020
               Width           =   855
            End
            Begin VB.TextBox txtStammdaten 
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
               Index           =   7
               Left            =   4800
               TabIndex        =   18
               Text            =   "99999999999999"
               ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
               Top             =   3660
               Width           =   2775
            End
            Begin VB.TextBox txtStammdaten 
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
               Index           =   6
               Left            =   4440
               TabIndex        =   16
               Text            =   "999"
               ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
               Top             =   2460
               Width           =   375
            End
            Begin VB.TextBox txtStammdaten 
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
               Index           =   5
               Left            =   4440
               TabIndex        =   12
               Text            =   "999"
               ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
               Top             =   2100
               Width           =   375
            End
            Begin VB.TextBox txtStammdaten 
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
               Index           =   4
               Left            =   4440
               TabIndex        =   11
               Text            =   "WWWWWW"
               ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
               Top             =   1620
               Width           =   1455
            End
            Begin VB.TextBox txtStammdaten 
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
               Index           =   3
               Left            =   4440
               TabIndex        =   10
               Text            =   "999"
               ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
               Top             =   1260
               Width           =   375
            End
            Begin VB.TextBox txtStammdaten 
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
               Index           =   2
               Left            =   4440
               TabIndex        =   8
               Text            =   "999"
               ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
               Top             =   900
               Width           =   375
            End
            Begin VB.TextBox txtStammdaten 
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
               Index           =   1
               Left            =   4440
               TabIndex        =   6
               Text            =   "999"
               ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
               Top             =   420
               Width           =   375
            End
            Begin VB.TextBox txtStammdaten 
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
               Index           =   0
               Left            =   4440
               TabIndex        =   4
               Text            =   "999"
               ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
               Top             =   60
               Width           =   375
            End
            Begin VB.TextBox txtStammdaten 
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
               Index           =   12
               Left            =   5040
               TabIndex        =   31
               Text            =   "999"
               ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
               Top             =   5280
               Width           =   375
            End
            Begin VB.Label lblStammdaten 
               Caption         =   "&Freitext"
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
               Left            =   6960
               TabIndex        =   26
               Top             =   1680
               Width           =   2055
            End
            Begin VB.Label lblStammdaten 
               Caption         =   "&Warengruppe"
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
               Left            =   4920
               TabIndex        =   24
               Top             =   840
               Width           =   4095
            End
            Begin VB.Label lblSection 
               Caption         =   "Label1"
               Height          =   255
               Index           =   0
               Left            =   2280
               TabIndex        =   108
               Top             =   5280
               Width           =   2175
            End
            Begin VB.Label lblStammdaten 
               Caption         =   "IndiBereiche"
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
               Left            =   360
               TabIndex        =   32
               Top             =   5880
               Width           =   4095
            End
            Begin VB.Label lblStammdaten 
               Caption         =   "ATC-Code"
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
               Left            =   360
               TabIndex        =   28
               Top             =   4740
               Width           =   4095
            End
            Begin VB.Label lblStammdaten 
               Caption         =   "&Lagercode"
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
               Left            =   360
               TabIndex        =   21
               Top             =   4380
               Width           =   4095
            End
            Begin VB.Label lblStammdaten 
               Caption         =   "&Norm-Größe"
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
               Left            =   360
               TabIndex        =   19
               Top             =   4020
               Width           =   4095
            End
            Begin VB.Label lblStammdaten 
               Caption         =   "&Ablauf"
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
               Left            =   360
               TabIndex        =   17
               Top             =   3660
               Width           =   4095
            End
            Begin VB.Label lblStammdaten 
               Caption         =   "&Kassen-Zeichen Zusatz"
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
               Left            =   0
               TabIndex        =   15
               Top             =   2460
               Width           =   4095
            End
            Begin VB.Label lblStammdaten 
               Caption         =   "&Kassen-Zeichen"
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
               Left            =   0
               TabIndex        =   14
               Top             =   2100
               Width           =   4095
            End
            Begin VB.Label lblStammdaten 
               Caption         =   "&Status"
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
               Left            =   0
               TabIndex        =   3
               Top             =   1560
               Width           =   4095
            End
            Begin VB.Label lblStammdaten 
               Caption         =   "Gültig"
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
               Left            =   0
               TabIndex        =   5
               Top             =   0
               Width           =   4095
            End
            Begin VB.Label lblStammdaten 
               Caption         =   "&Liefercode"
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
               Left            =   0
               TabIndex        =   9
               Top             =   0
               Width           =   4095
            End
            Begin VB.Label lblStammdaten 
               Caption         =   "&Hersteller"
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
               Left            =   0
               TabIndex        =   7
               Top             =   0
               Width           =   4095
            End
            Begin VB.Label lblStammdaten 
               Caption         =   "&Rezept-Zeichen"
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
               Left            =   0
               TabIndex        =   13
               Top             =   0
               Width           =   4095
            End
            Begin VB.Label lblStammdaten 
               Caption         =   "Indikation"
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
               Left            =   600
               TabIndex        =   30
               Top             =   5280
               Width           =   4095
            End
         End
         Begin VB.Frame fmeStammdaten 
            Caption         =   "Frame1"
            Height          =   6495
            Index           =   1
            Left            =   -74640
            TabIndex        =   80
            Top             =   240
            Width           =   9735
            Begin VB.ComboBox cboStammdaten2 
               Height          =   315
               Index           =   1
               Left            =   5400
               Style           =   2  'Dropdown-Liste
               TabIndex        =   149
               Top             =   840
               Width           =   1935
            End
            Begin VB.TextBox txtStammdaten2 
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
               Index           =   12
               Left            =   6120
               TabIndex        =   59
               Text            =   "999"
               ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
               Top             =   4680
               Width           =   375
            End
            Begin VB.ComboBox cboStammdaten2 
               Height          =   315
               Index           =   0
               Left            =   5400
               Style           =   2  'Dropdown-Liste
               TabIndex        =   60
               Top             =   480
               Width           =   1935
            End
            Begin VB.TextBox txtStammdaten2 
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
               Index           =   14
               Left            =   6720
               TabIndex        =   64
               Text            =   "999"
               ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
               Top             =   5760
               Width           =   375
            End
            Begin VB.TextBox txtStammdaten2 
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
               Index           =   13
               Left            =   6720
               TabIndex        =   62
               Text            =   "999"
               ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
               Top             =   5160
               Width           =   375
            End
            Begin VB.TextBox txtStammdaten2 
               Alignment       =   1  'Rechts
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
               Index           =   8
               Left            =   7920
               TabIndex        =   51
               Text            =   "999"
               ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
               Top             =   1080
               Width           =   375
            End
            Begin VB.TextBox txtStammdaten2 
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
               Index           =   11
               Left            =   1920
               TabIndex        =   57
               Text            =   "999"
               ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
               Top             =   600
               Width           =   375
            End
            Begin VB.TextBox txtStammdaten2 
               Alignment       =   1  'Rechts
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
               Index           =   9
               Left            =   1920
               TabIndex        =   53
               Text            =   "999"
               ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
               Top             =   1200
               Width           =   375
            End
            Begin VB.TextBox txtStammdaten2 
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
               Index           =   10
               Left            =   4560
               TabIndex        =   55
               Text            =   "999"
               ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
               Top             =   1200
               Width           =   375
            End
            Begin VB.Frame fmeSenkrecht 
               Caption         =   "Frame1"
               Height          =   1935
               Index           =   1
               Left            =   1440
               TabIndex        =   111
               Top             =   1680
               Width           =   615
            End
            Begin VB.CheckBox chkStammdaten2 
               Caption         =   "Apotheken-Rabatt"
               Height          =   375
               Index           =   0
               Left            =   120
               TabIndex        =   65
               Top             =   1680
               Width           =   5535
            End
            Begin VB.TextBox txtStammdaten2 
               Alignment       =   1  'Rechts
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
               Index           =   7
               Left            =   4440
               TabIndex        =   49
               Text            =   "999"
               ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
               Top             =   4140
               Width           =   375
            End
            Begin VB.TextBox txtStammdaten2 
               Alignment       =   1  'Rechts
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
               Index           =   6
               Left            =   4440
               TabIndex        =   47
               Text            =   "999"
               ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
               Top             =   3660
               Width           =   375
            End
            Begin VB.TextBox txtStammdaten2 
               Alignment       =   1  'Rechts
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
               Index           =   4
               Left            =   4440
               TabIndex        =   43
               Text            =   "999"
               ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
               Top             =   2640
               Width           =   375
            End
            Begin VB.TextBox txtStammdaten2 
               Alignment       =   1  'Rechts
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
               Index           =   5
               Left            =   4440
               TabIndex        =   45
               Text            =   "999"
               ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
               Top             =   3300
               Width           =   375
            End
            Begin VB.TextBox txtStammdaten2 
               Alignment       =   1  'Rechts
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
               Index           =   3
               Left            =   4440
               TabIndex        =   41
               Text            =   "999"
               ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
               Top             =   2220
               Width           =   375
            End
            Begin VB.TextBox txtStammdaten2 
               Alignment       =   1  'Rechts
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
               Index           =   2
               Left            =   4560
               TabIndex        =   39
               Text            =   "999"
               ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
               Top             =   1140
               Width           =   375
            End
            Begin VB.TextBox txtStammdaten2 
               Alignment       =   1  'Rechts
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
               Index           =   1
               Left            =   4560
               TabIndex        =   37
               Text            =   "999"
               ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
               Top             =   720
               Width           =   375
            End
            Begin VB.TextBox txtStammdaten2 
               Alignment       =   1  'Rechts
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
               Index           =   0
               Left            =   4560
               TabIndex        =   35
               Text            =   "999"
               ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
               Top             =   240
               Width           =   375
            End
            Begin VB.CheckBox chkStammdaten2 
               Caption         =   "Hersteller-Rabatt"
               Height          =   375
               Index           =   1
               Left            =   120
               TabIndex        =   66
               Top             =   5760
               Width           =   3015
            End
            Begin MSFlexGridLib.MSFlexGrid flxStammdaten2 
               Height          =   1215
               Index           =   0
               Left            =   2160
               TabIndex        =   116
               Top             =   5040
               Width           =   1455
               _ExtentX        =   2566
               _ExtentY        =   2143
               _Version        =   393216
            End
            Begin VB.Label lblStammdatenZusatz2 
               Caption         =   "Änderung am: 99.99.9999"
               Height          =   375
               Index           =   2
               Left            =   5280
               TabIndex        =   222
               Top             =   2640
               Width           =   1575
            End
            Begin VB.Label lblStammdaten2 
               Caption         =   "USt"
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
               Left            =   4200
               TabIndex        =   58
               Top             =   4680
               Width           =   2520
            End
            Begin VB.Label lblStammdaten2 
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
               Index           =   14
               Left            =   4080
               TabIndex        =   63
               Top             =   5760
               Width           =   2520
            End
            Begin VB.Label lblStammdaten2 
               Caption         =   "Kennzeichen Aufschlag"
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
               Left            =   4080
               TabIndex        =   61
               Top             =   5160
               Width           =   2520
            End
            Begin VB.Label lblStammdatenZusatz2 
               Caption         =   "Änderung am: 99.99.9999"
               Height          =   375
               Index           =   1
               Left            =   5520
               TabIndex        =   115
               Top             =   2040
               Width           =   1575
            End
            Begin VB.Label lblStammdatenZusatz2 
               Caption         =   "(Für Erwachsene keine Erstattung)"
               Height          =   375
               Index           =   0
               Left            =   5520
               TabIndex        =   114
               Top             =   1680
               Width           =   1575
            End
            Begin VB.Label lblStammdaten2 
               Caption         =   "AVP empf"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   12
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   375
               Index           =   8
               Left            =   5640
               TabIndex        =   50
               Top             =   1080
               Width           =   2520
            End
            Begin VB.Label lblStammdaten2 
               Caption         =   "HAP"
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
               Left            =   0
               TabIndex        =   56
               Top             =   600
               Width           =   2520
            End
            Begin VB.Label lblStammdaten2 
               Caption         =   "KVA"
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
               Left            =   0
               TabIndex        =   52
               Top             =   1200
               Width           =   2520
            End
            Begin VB.Label lblStammdaten2 
               Caption         =   "USt"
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
               Left            =   2760
               TabIndex        =   54
               Top             =   1200
               Width           =   2520
            End
            Begin VB.Label lblSection2 
               Caption         =   "Label1"
               Height          =   255
               Index           =   0
               Left            =   960
               TabIndex        =   112
               Top             =   3720
               Width           =   2175
            End
            Begin VB.Label lblStammdaten2 
               Caption         =   "AVP alt"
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
               Left            =   0
               TabIndex        =   48
               Top             =   4080
               Width           =   4095
            End
            Begin VB.Label lblStammdaten2 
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
               Left            =   0
               TabIndex        =   46
               Top             =   3600
               Width           =   4095
            End
            Begin VB.Label lblStammdaten2 
               Caption         =   "&Apotheke"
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
               Left            =   120
               TabIndex        =   42
               Top             =   2760
               Width           =   4095
            End
            Begin VB.Label lblStammdaten2 
               Caption         =   "Anzahl &Kopien"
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
               Left            =   0
               TabIndex        =   44
               Top             =   3240
               Width           =   4095
            End
            Begin VB.Label lblStammdaten2 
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
               Left            =   0
               TabIndex        =   40
               Top             =   2160
               Width           =   4095
            End
            Begin VB.Label lblStammdaten2 
               Caption         =   "&Festbetrag"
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
               Left            =   120
               TabIndex        =   38
               Top             =   1080
               Width           =   4095
            End
            Begin VB.Label lblStammdaten2 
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
               Left            =   120
               TabIndex        =   36
               Top             =   720
               Width           =   4095
            End
            Begin VB.Label lblStammdaten2 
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
               Left            =   120
               TabIndex        =   34
               Top             =   240
               Width           =   4095
            End
         End
         Begin VB.Frame fmeStammdaten 
            Caption         =   "Frame1"
            Height          =   5535
            Index           =   2
            Left            =   -75240
            TabIndex        =   84
            Top             =   600
            Width           =   11175
            Begin VB.TextBox txtStammdaten3 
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
               Index           =   16
               Left            =   3240
               TabIndex        =   103
               Text            =   "999"
               ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
               Top             =   4800
               Width           =   375
            End
            Begin VB.TextBox txtStammdaten3 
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
               Index           =   15
               Left            =   3960
               TabIndex        =   99
               Text            =   "999"
               ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
               Top             =   3600
               Width           =   375
            End
            Begin VB.TextBox txtStammdaten3 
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
               Index           =   14
               Left            =   3840
               TabIndex        =   101
               Text            =   "999"
               ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
               Top             =   4080
               Width           =   375
            End
            Begin VB.TextBox txtStammdaten3 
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
               Index           =   13
               Left            =   8880
               TabIndex        =   135
               Text            =   "999"
               ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
               Top             =   4320
               Width           =   375
            End
            Begin VB.ComboBox cboStammdaten3 
               Height          =   315
               Index           =   0
               Left            =   7080
               Style           =   2  'Dropdown-Liste
               TabIndex        =   136
               Top             =   360
               Width           =   1935
            End
            Begin VB.ComboBox cboStammdaten3 
               Height          =   315
               Index           =   1
               Left            =   7080
               Style           =   2  'Dropdown-Liste
               TabIndex        =   134
               Top             =   840
               Width           =   1935
            End
            Begin VB.TextBox txtStammdaten3 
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
               Index           =   12
               Left            =   9240
               TabIndex        =   131
               Text            =   "999"
               ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
               Top             =   3480
               Width           =   375
            End
            Begin VB.TextBox txtStammdaten3 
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
               Index           =   11
               Left            =   9480
               TabIndex        =   129
               Text            =   "999"
               ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
               Top             =   3000
               Width           =   375
            End
            Begin VB.TextBox txtStammdaten3 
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
               Index           =   10
               Left            =   9720
               TabIndex        =   127
               Text            =   "999"
               ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
               Top             =   2520
               Width           =   375
            End
            Begin VB.TextBox txtStammdaten3 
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
               Index           =   9
               Left            =   10080
               TabIndex        =   125
               Text            =   "999"
               ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
               Top             =   2160
               Width           =   375
            End
            Begin VB.TextBox txtStammdaten3 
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
               Index           =   8
               Left            =   10080
               TabIndex        =   123
               Text            =   "999"
               ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
               Top             =   1800
               Width           =   375
            End
            Begin VB.TextBox txtStammdaten3 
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
               Index           =   7
               Left            =   10200
               TabIndex        =   121
               Text            =   "999"
               ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
               Top             =   1440
               Width           =   375
            End
            Begin VB.TextBox txtStammdaten3 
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
               Index           =   6
               Left            =   3360
               TabIndex        =   98
               Text            =   "999"
               ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
               Top             =   3600
               Width           =   375
            End
            Begin VB.TextBox txtStammdaten3 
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
               Index           =   5
               Left            =   3480
               TabIndex        =   96
               Text            =   "999"
               ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
               Top             =   1080
               Width           =   375
            End
            Begin VB.TextBox txtStammdaten3 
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
               Index           =   4
               Left            =   3480
               TabIndex        =   94
               Text            =   "999"
               ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
               Top             =   600
               Width           =   375
            End
            Begin VB.TextBox txtStammdaten3 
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
               Index           =   3
               Left            =   3480
               TabIndex        =   92
               Text            =   "999"
               ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
               Top             =   120
               Width           =   375
            End
            Begin VB.Frame fmeSenkrecht 
               Caption         =   "Frame1"
               Height          =   1935
               Index           =   2
               Left            =   0
               TabIndex        =   109
               Top             =   0
               Width           =   615
            End
            Begin VB.TextBox txtStammdaten3 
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
               Index           =   0
               Left            =   6120
               TabIndex        =   86
               Text            =   "999"
               ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
               Top             =   780
               Width           =   375
            End
            Begin VB.TextBox txtStammdaten3 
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
               Index           =   1
               Left            =   6120
               TabIndex        =   88
               Text            =   "999"
               ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
               Top             =   1620
               Width           =   375
            End
            Begin VB.TextBox txtStammdaten3 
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
               Index           =   2
               Left            =   6960
               TabIndex        =   90
               Text            =   "999"
               ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
               Top             =   2340
               Width           =   375
            End
            Begin MSFlexGridLib.MSFlexGrid flxStammdaten3 
               Height          =   1215
               Index           =   1
               Left            =   4680
               TabIndex        =   137
               Top             =   3600
               Width           =   1455
               _ExtentX        =   2566
               _ExtentY        =   2143
               _Version        =   393216
            End
            Begin VB.Label lblStammdaten3 
               Caption         =   "&RowaÜberlagerKz"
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
               Left            =   720
               TabIndex        =   102
               Top             =   4920
               Width           =   2160
            End
            Begin VB.Label lblStammdaten3 
               Caption         =   "&Warengruppe"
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
               Left            =   960
               TabIndex        =   100
               Top             =   4200
               Width           =   2160
            End
            Begin VB.Label lblStammdaten3 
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
               Left            =   6600
               TabIndex        =   133
               Top             =   4440
               Width           =   2160
            End
            Begin VB.Label lblStammdaten3 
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
               Index           =   12
               Left            =   6840
               TabIndex        =   132
               Top             =   3600
               Width           =   2160
            End
            Begin VB.Label lblStammdaten3 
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
               Index           =   11
               Left            =   7080
               TabIndex        =   130
               Top             =   3120
               Width           =   2160
            End
            Begin VB.Label lblStammdaten3 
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
               Index           =   10
               Left            =   7320
               TabIndex        =   128
               Top             =   2640
               Width           =   2160
            End
            Begin VB.Label lblStammdaten3 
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
               Index           =   9
               Left            =   7680
               TabIndex        =   126
               Top             =   2280
               Width           =   2160
            End
            Begin VB.Label lblStammdaten3 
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
               Index           =   8
               Left            =   7680
               TabIndex        =   124
               Top             =   1920
               Width           =   2160
            End
            Begin VB.Label lblStammdaten3 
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
               Index           =   7
               Left            =   7800
               TabIndex        =   122
               Top             =   1560
               Width           =   2160
            End
            Begin VB.Label lblStammdaten3 
               Caption         =   "&Lagercode"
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
               Left            =   1200
               TabIndex        =   97
               Top             =   3600
               Width           =   2160
            End
            Begin VB.Label lblStammdaten3 
               Caption         =   "Angelegt am"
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
               Left            =   600
               TabIndex        =   95
               Top             =   1080
               Width           =   2160
            End
            Begin VB.Label lblStammdaten3 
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
               Index           =   4
               Left            =   600
               TabIndex        =   93
               Top             =   600
               Width           =   2160
            End
            Begin VB.Label lblStammdaten3 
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
               Index           =   3
               Left            =   240
               TabIndex        =   91
               Top             =   120
               Width           =   2160
            End
            Begin VB.Label lblSection3 
               Caption         =   "Label1"
               Height          =   255
               Index           =   0
               Left            =   0
               TabIndex        =   110
               Top             =   0
               Width           =   2175
            End
            Begin VB.Label lblStammdaten3 
               Caption         =   "&Strichcode"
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
               Left            =   1680
               TabIndex        =   85
               Top             =   720
               Width           =   4095
            End
            Begin VB.Label lblStammdaten3 
               Caption         =   "Int. Streichung/2 abgeb."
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
               Left            =   1680
               TabIndex        =   87
               Top             =   1560
               Width           =   4095
            End
            Begin VB.Label lblStammdaten3 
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
               Index           =   2
               Left            =   2520
               TabIndex        =   89
               Top             =   2280
               Width           =   4095
            End
         End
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
         TabIndex        =   148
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
         TabIndex        =   147
         Top             =   0
         Width           =   615
      End
      Begin VB.Label lblHeader 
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
         Left            =   1440
         TabIndex        =   0
         Top             =   2280
         Width           =   1935
      End
      Begin VB.Label lblHeaderWert 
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
         Left            =   1320
         TabIndex        =   83
         Top             =   2640
         Width           =   1935
      End
      Begin VB.Label lblAuswahl 
         Caption         =   "&Name/Nr#"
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
         Left            =   120
         TabIndex        =   82
         Top             =   5520
         Width           =   1935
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
         TabIndex        =   72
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
         TabIndex        =   71
         Top             =   270
         Width           =   1935
      End
   End
   Begin MSFlexGridLib.MSFlexGrid flxDruckSort 
      Height          =   735
      Left            =   0
      TabIndex        =   150
      Top             =   0
      Visible         =   0   'False
      Width           =   1695
      _ExtentX        =   2990
      _ExtentY        =   1296
      _Version        =   393216
   End
   Begin MSFlexGridLib.MSFlexGrid flxQuittieren 
      Height          =   375
      Left            =   6000
      TabIndex        =   220
      Top             =   0
      Visible         =   0   'False
      Width           =   1215
      _ExtentX        =   2143
      _ExtentY        =   661
      _Version        =   393216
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
            Picture         =   "ArtStamm.frx":020E
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "ArtStamm.frx":0320
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "ArtStamm.frx":05B2
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "ArtStamm.frx":06C4
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "ArtStamm.frx":07D6
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "ArtStamm.frx":0A68
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "ArtStamm.frx":0CFA
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "ArtStamm.frx":0E0C
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "ArtStamm.frx":1126
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "ArtStamm.frx":1440
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "ArtStamm.frx":175A
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "ArtStamm.frx":1A74
            Key             =   ""
         EndProperty
         BeginProperty ListImage13 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "ArtStamm.frx":1D8E
            Key             =   ""
         EndProperty
         BeginProperty ListImage14 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "ArtStamm.frx":2020
            Key             =   ""
         EndProperty
         BeginProperty ListImage15 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "ArtStamm.frx":233A
            Key             =   ""
         EndProperty
         BeginProperty ListImage16 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "ArtStamm.frx":2654
            Key             =   ""
         EndProperty
         BeginProperty ListImage17 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "ArtStamm.frx":296E
            Key             =   ""
         EndProperty
         BeginProperty ListImage18 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "ArtStamm.frx":2C88
            Key             =   ""
         EndProperty
         BeginProperty ListImage19 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "ArtStamm.frx":2D9A
            Key             =   ""
         EndProperty
         BeginProperty ListImage20 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "ArtStamm.frx":302C
            Key             =   ""
         EndProperty
         BeginProperty ListImage21 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "ArtStamm.frx":313E
            Key             =   ""
         EndProperty
         BeginProperty ListImage22 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "ArtStamm.frx":33D0
            Key             =   ""
         EndProperty
         BeginProperty ListImage23 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "ArtStamm.frx":36EA
            Key             =   ""
         EndProperty
         BeginProperty ListImage24 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "ArtStamm.frx":3A04
            Key             =   ""
         EndProperty
         BeginProperty ListImage25 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "ArtStamm.frx":3D1E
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
            Picture         =   "ArtStamm.frx":4038
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "ArtStamm.frx":42CA
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "ArtStamm.frx":45E4
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "ArtStamm.frx":48FE
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "ArtStamm.frx":4A10
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "ArtStamm.frx":4CA2
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "ArtStamm.frx":4FBC
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "ArtStamm.frx":50CE
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "ArtStamm.frx":53E8
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "ArtStamm.frx":5702
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "ArtStamm.frx":5A1C
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "ArtStamm.frx":5D36
            Key             =   ""
         EndProperty
         BeginProperty ListImage13 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "ArtStamm.frx":6050
            Key             =   ""
         EndProperty
         BeginProperty ListImage14 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "ArtStamm.frx":62E2
            Key             =   ""
         EndProperty
         BeginProperty ListImage15 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "ArtStamm.frx":65FC
            Key             =   ""
         EndProperty
         BeginProperty ListImage16 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "ArtStamm.frx":6916
            Key             =   ""
         EndProperty
         BeginProperty ListImage17 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "ArtStamm.frx":6C30
            Key             =   ""
         EndProperty
         BeginProperty ListImage18 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "ArtStamm.frx":6F4A
            Key             =   ""
         EndProperty
         BeginProperty ListImage19 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "ArtStamm.frx":71DC
            Key             =   ""
         EndProperty
         BeginProperty ListImage20 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "ArtStamm.frx":746E
            Key             =   ""
         EndProperty
         BeginProperty ListImage21 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "ArtStamm.frx":7700
            Key             =   ""
         EndProperty
         BeginProperty ListImage22 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "ArtStamm.frx":7992
            Key             =   ""
         EndProperty
         BeginProperty ListImage23 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "ArtStamm.frx":7CAC
            Key             =   ""
         EndProperty
         BeginProperty ListImage24 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "ArtStamm.frx":7FC6
            Key             =   ""
         EndProperty
         BeginProperty ListImage25 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "ArtStamm.frx":82E0
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin VB.Menu mnuDatei 
      Caption         =   "&Datei"
      Begin VB.Menu mnuDateiInd 
         Caption         =   "&Artikeldaten"
         Index           =   0
      End
      Begin VB.Menu mnuDateiInd 
         Caption         =   "&Hilfstaxe"
         Index           =   1
      End
      Begin VB.Menu mnuDateiInd 
         Caption         =   "&Merkzettel"
         Index           =   2
      End
      Begin VB.Menu mnuDateiInd 
         Caption         =   "&SonderPreise"
         Index           =   3
      End
      Begin VB.Menu mnuDummy9 
         Caption         =   "-"
      End
      Begin VB.Menu mnuDrucken 
         Caption         =   "&Drucken"
         Begin VB.Menu mnuDruckenInd 
            Caption         =   "&Infotexte"
            Index           =   0
         End
         Begin VB.Menu mnuDruckenInd 
            Caption         =   "&Artikel-Listen"
            Index           =   1
         End
         Begin VB.Menu mnuDruckenInd 
            Caption         =   "&Verfalldaten"
            Index           =   2
         End
         Begin VB.Menu mnuDruckenInd 
            Caption         =   "&Merkzettel"
            Index           =   3
         End
         Begin VB.Menu mnuDruckenInd 
            Caption         =   "&Teurer/Billiger"
            Index           =   4
         End
         Begin VB.Menu mnuDummy7 
            Caption         =   "-"
         End
         Begin VB.Menu mnuIntegritaet 
            Caption         =   "Daten&integrität"
            Begin VB.Menu mnuIntegritaetInd 
               Caption         =   "&Artikel ohne Statistikdaten"
               Index           =   0
            End
            Begin VB.Menu mnuIntegritaetInd 
               Caption         =   "&Statistik ohne Artikeldaten"
               Index           =   1
            End
         End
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
         Caption         =   "&Bestellen"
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
         Caption         =   "&Kalkulationsparameter"
         Index           =   13
         Shortcut        =   +{F6}
      End
      Begin VB.Menu mnuBearbeitenInd 
         Caption         =   "&ProduktInfo"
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
      Begin VB.Menu mnuLagerstand 
         Caption         =   "Lagerstand &POS"
         Shortcut        =   ^P
      End
      Begin VB.Menu mnuAVP 
         Caption         =   "A&VP"
         Shortcut        =   ^V
      End
      Begin VB.Menu mnuArtikelInfo 
         Caption         =   "Artikel-&Info"
         Shortcut        =   ^I
      End
      Begin VB.Menu mnuDummy1 
         Caption         =   "-"
      End
      Begin VB.Menu mnuCave 
         Caption         =   "&CAVE"
         Shortcut        =   ^C
      End
      Begin VB.Menu mnuDummy11 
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
      Begin VB.Menu mnuDummy4 
         Caption         =   "-"
      End
      Begin VB.Menu mnuInfoBereich 
         Caption         =   "&Infobereich"
      End
      Begin VB.Menu mnuUeberschriften 
         Caption         =   "&Überschriften"
      End
   End
   Begin VB.Menu mnuExtras 
      Caption         =   "E&xtras"
      Begin VB.Menu mnuReorg 
         Caption         =   "&Reorganisieren"
         Begin VB.Menu mnuReorgInd 
            Caption         =   "&Artikeldaten"
            Index           =   0
         End
         Begin VB.Menu mnuReorgInd 
            Caption         =   "&Statistikdaten"
            Index           =   1
         End
         Begin VB.Menu mnuReorgInd 
            Caption         =   "&Netto-Netto-AEP"
            Index           =   2
         End
         Begin VB.Menu mnuReorgInd 
            Caption         =   "&Merkzettel"
            Index           =   3
         End
         Begin VB.Menu mnuReorgInd 
            Caption         =   "&Hilfstaxe"
            Index           =   4
         End
         Begin VB.Menu mnuReorgInd 
            Caption         =   "&Infotexte"
            Index           =   5
         End
      End
      Begin VB.Menu mnuDummy6 
         Caption         =   "-"
      End
      Begin VB.Menu mnuKontrollen 
         Caption         =   "&Kontrollen"
         Begin VB.Menu mnuKontrollenInd 
            Caption         =   "&Artikel-Listen"
            Index           =   0
         End
         Begin VB.Menu mnuKontrollenInd 
            Caption         =   "&Verfalldaten"
            Index           =   1
         End
      End
      Begin VB.Menu mnuDummy8 
         Caption         =   "-"
      End
      Begin VB.Menu mnuOptionen 
         Caption         =   "&Optionen ..."
      End
   End
End
Attribute VB_Name = "frmArtStamm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Const INI_SECTION = "ArtikelStamm"
Const INFO_SECTION = "Infobereich ArtikelStamm"
Const ARBEIT_SECTION = "Arbeitsbereich ArtikelStamm"

Const PROF_DB = "PROFILE.MDB"

Dim WithEvents opToolbar As clsToolbar
Attribute opToolbar.VB_VarHelpID = -1
Dim opBereich As clsOpBereiche
Dim InfoMain As clsInfoBereich
'Dim ArbeitMain As clsArbeitBereich

Dim HochfahrenAktiv%

Dim ArtikelStatistik%
Dim InfoBereich%
Dim Ueberschriften%

Dim ProgrammModus%

Dim FabsErrf%
Dim FabsRecno&

Dim INI_DATEI As String

Dim KeinRowColChange%

'''''''''''''''''''''''
Dim TxtInd%
Dim iEditModus%

Dim OrgBevorratungsZeit%
Dim OrgFakturenRabatt#
'''''''''''''''''''''''

Dim EditAktiv%
Dim StatistikEditAktiv%

Dim AnzLblHeader%
Dim AnzLblAuswahl%
Dim AnzLblAnzahl%

Dim OrgAlpha$
Dim OrgMatch$
Dim OrgVersNr$
Dim OrgEan$

Dim NeuerLief%


Dim Aneu%, Sneu%

Dim PhCareTypen$(4)
Dim NnEkTypen$(8)

Dim EditObj As Object

Dim OrgAep#
Dim OrgFap#
Dim OrgPk%

Dim LastTxt$

Dim MerkzettelBookmarks() As Variant


Private Const DefErrModul = "ArtStamm.FRM"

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
Static OrgTabEnabled%

KeinRowColChange% = True
Select Case NeuerModus%
    Case 0
        mnuDatei.Enabled = True
        mnuBearbeiten.Enabled = True
        mnuAnsicht.Enabled = True
        mnuExtras.Enabled = True
        
        mnuBearbeitenInd(MENU_F2).Enabled = True
        mnuBearbeitenInd(MENU_F3).Enabled = True
        mnuBearbeitenInd(MENU_F4).Enabled = True
        mnuBearbeitenInd(MENU_F5).Enabled = True
        mnuBearbeitenInd(MENU_F6).Enabled = True 'false
        mnuBearbeitenInd(MENU_F7).Enabled = False
        mnuBearbeitenInd(MENU_F8).Enabled = True
        mnuBearbeitenInd(MENU_F9).Enabled = True
        mnuBearbeitenInd(MENU_SF2).Enabled = False
        mnuBearbeitenInd(MENU_SF3).Enabled = True
        mnuBearbeitenInd(MENU_SF4).Enabled = True
        mnuBearbeitenInd(MENU_SF5).Enabled = False
        mnuBearbeitenInd(MENU_SF6).Enabled = True
        mnuBearbeitenInd(MENU_SF7).Enabled = 0  'ProduktInfoOk%
        mnuBearbeitenInd(MENU_SF8).Enabled = False
        
        mnuBearbeitenLayout.Checked = False
        
        cmdOk(0).Default = True
        cmdEsc(0).Cancel = True
        
        tabStammdaten.Enabled = OrgTabEnabled%
        If (OrgTabEnabled%) Then
            tabStammdaten.Enabled = True
            tabStammdaten.SetFocus
        Else
            For i% = 0 To (AnzLblAuswahl% - 1)
                txtAuswahl(i%).Enabled = True
            Next i%
            txtAuswahl(0).SetFocus
        End If

'        flxarbeit(0).SelectionMode = flexSelectionByRow
'        flxarbeit(0).col = 0
'        flxarbeit(0).ColSel = flxarbeit(0).Cols - 1
        
'        flxarbeit(0).BackColorSel = vbHighlight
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
        mnuExtras.Enabled = False
        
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
        
        OrgTabEnabled% = tabStammdaten.Enabled
        If (OrgTabEnabled%) Then
            tabStammdaten.Enabled = False
        Else
            For i% = 0 To (AnzLblAuswahl% - 1)
                txtAuswahl(i%).Enabled = False
            Next i%
        End If

'        flxarbeit(0).SelectionMode = flexSelectionFree
'        flxarbeit(0).col = flxarbeit(0).Cols - 1
'        flxarbeit(0).ColSel = flxarbeit(0).col
        
'        flxarbeit(0).BackColorSel = vbMagenta
        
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

Private Sub cboStammdaten2_Click(index As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("cboStammdaten2_Click")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
Select Case DefErrAnswer(Err.Source, Err.Number, Err.Description, DefErrModul)
Case vbRetry
  Resume
Case vbIgnore
  Resume Next
End Select
End
DefErrEnd:
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!

'If (Index = 0) Then
    EditAktiv% = True
'End If

Call DefErrPop
End Sub

Private Sub cboStammdaten2_GotFocus(index As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("cboStammdaten2_GotFocus")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
Select Case DefErrAnswer(Err.Source, Err.Number, Err.Description, DefErrModul)
Case vbRetry
  Resume
Case vbIgnore
  Resume Next
End Select
End
DefErrEnd:
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!

If (index = 1) Then
    OrgPk% = cboStammdaten2(index).ListIndex
End If

Call DefErrPop
End Sub

Private Sub cboStammdaten2_LostFocus(index As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("cboStammdaten2_LostFocus")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
Select Case DefErrAnswer(Err.Source, Err.Number, Err.Description, DefErrModul)
Case vbRetry
  Resume
Case vbIgnore
  Resume Next
End Select
End
DefErrEnd:
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!

If (index = 1) Then
    If (OrgPk% <> cboStammdaten2(index).ListIndex) Then
        EditAktiv% = True
        If (MsgBox("AVP neu kalkulieren?", vbQuestion Or vbYesNo Or vbDefaultButton1) = vbYes) Then
            Call AvpKalkTabelle(cboStammdaten2(1).text)
        End If
    End If
    OrgPk% = -1
End If

Call DefErrPop
End Sub

Private Sub cboStammdaten3_Click(index As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("cboStammdaten3_Click")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
Select Case DefErrAnswer(Err.Source, Err.Number, Err.Description, DefErrModul)
Case vbRetry
  Resume
Case vbIgnore
  Resume Next
End Select
End
DefErrEnd:
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!

If (cboStammdaten3(index).Enabled) Then
    EditAktiv% = True
End If

Call DefErrPop
End Sub

Private Sub cboStammdaten7_Click(index As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("cboStammdaten7_Click")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
Select Case DefErrAnswer(Err.Source, Err.Number, Err.Description, DefErrModul)
Case vbRetry
  Resume
Case vbIgnore
  Resume Next
End Select
End
DefErrEnd:
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!

If (cboStammdaten7(index).Enabled) Then
    EditAktiv% = True
End If

Call DefErrPop
End Sub

Private Sub chkStammdaten2_Click(index As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("chkStammdaten2_Click")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
Select Case DefErrAnswer(Err.Source, Err.Number, Err.Description, DefErrModul)
Case vbRetry
  Resume
Case vbIgnore
  Resume Next
End Select
End
DefErrEnd:
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!

If (chkStammdaten2(0).Enabled) Then
    EditAktiv% = True
End If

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
    Caption = "Stammdaten Artikel"
ElseIf (index = 1) Then
    StammdatenModus% = 3
    Caption = "Stammdaten Hilfstaxe"
ElseIf (index = 2) Then
    frmMerkzettel.Show 1
    If (StammdatenPzn$ <> "") Then
        txtAuswahl(0).text = StammdatenPzn$
        Call StammdatenBefuellen(True, True)
    End If
    Call DefErrPop: Exit Sub
Else
    frmSonderPr.Show 1
End If
Call EnableAuswahl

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
ElseIf (ActiveControl.Name = flxQuittieren.Name) Then
    flxQuittieren.Visible = False
ElseIf (ActiveControl.Name = txtAuswahl(0).Name) Then
    For i% = 0 To (AnzLblAuswahl% - 1)
        txtAuswahl(i%).text = ""
    Next i%
    txtAuswahl(0).SetFocus
Else
    If (CheckÄnderung = 0) Then
        Call DefErrPop: Exit Sub
    End If
    
    If (AufrufMitLief%) Then
        Call ProgrammEnde
    Else
        Call EnableAuswahl
    End If
End If

'h$ = ""
'Unload Me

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
Dim i%, KuNr%, ind%, erg%, row%, col%, iSendKeys%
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
ElseIf (ActiveControl.Name = cmdOk(0).Name) Then
    Call StammdatenSpeichern
    EditErg% = True
    Unload Me
ElseIf (ActiveControl.Name = flxQuittieren.Name) Then
    Call flxQuittieren_DblClick
ElseIf (ActiveControl.Name = txtAuswahl(0).Name) Then
        txt$ = Trim(txtAuswahl(0).text)
        
        LastTxt$ = txt$
        
'        KuNr% = IstNummer%(txt$)
'        If (KuNr% > 0) Then
'            kund.GetFirstRecord
'            If (KuNr% <= kund.erstmax) Then
'                StammdatenPzn$ = Format(KuNr%, "0")
'                Call StammdatenBefuellen(kund.IstFrei(KuNr%))
'            ElseIf (KuNr% = (kund.erstmax + 1)) Then
'                cmdToolbar(1).Value = True
'            Else
'                Call AnzahlKundenErweitern(KuNr%)
'            End If
'        Else
            sErg$ = Matchcode(StammdatenModus%, pzn$, txt$, True, True, True)
            If (sErg$ <> "") Then
                StammdatenPzn$ = pzn$
                Call StammdatenBefuellen
            Else
                txtAuswahl(0).SetFocus
            End If
'        End If
ElseIf (ActiveControl.Name = flxStammdaten2(0).Name) Then
    Set EditObj = flxStammdaten2(ActiveControl.index)
    Call EditSatz
ElseIf (ActiveControl.Name = flxStammdaten3(1).Name) Then
    Set EditObj = flxStammdaten3(ActiveControl.index)
    Call EditSatz
ElseIf (ActiveControl.Name = flxStammdaten4(0).Name) Then
    Set EditObj = flxStammdaten4(ActiveControl.index)
    Call EditSatz
ElseIf (ActiveControl.Name = flxStammdaten5(0).Name) Then
    Set EditObj = flxStammdaten5(ActiveControl.index)
    Call EditSatz
ElseIf (ActiveControl.Name = flxStammdaten6(0).Name) Then
    Set EditObj = flxStammdaten6(ActiveControl.index)
    Call EditSatz
'ElseIf (ActiveControl.Name = chkKundenBlatt(0).Name) Then
'    chkKundenBlatt(ActiveControl.Index).Value = (chkKundenBlatt(ActiveControl.Index).Value + 1) Mod 2
'    SendKeys "{TAB}", True
'ElseIf (ActiveControl.Name = chkKundenBlatt2(0).Name) Then
'    chkKundenBlatt2(ActiveControl.Index).Value = (chkKundenBlatt2(ActiveControl.Index).Value + 1) Mod 2
'    SendKeys "{TAB}", True
'ElseIf (ActiveControl.Name = chkKundenBlatt3(0).Name) Then
'    chkKundenBlatt3(ActiveControl.Index).Value = (chkKundenBlatt3(ActiveControl.Index).Value + 1) Mod 2
'    SendKeys "{TAB}", True
Else
    iSendKeys% = True
    If (para.Land = "A") And (ActiveControl.Name = txtStammdaten(0).Name) Then
        If (ActiveControl.index = 12) Then
            h$ = Trim(txtStammdaten(12).text)
            If (h$ <> "") Then
                For i% = 1 To Len(h$)
                    If (InStr("0123456789", Mid$(h$, i%, 1)) = 0) Then
                        iSendKeys% = 0
                        Exit For
                    End If
                Next i%
            End If
        End If
    End If
    If (iSendKeys%) Then
        SendKeys "{TAB}", True
    Else
        txt$ = h$
        sErg$ = Matchcode(0, pzn$, txt$, True, True, True)
        If (sErg$ <> "") Then
            txtStammdaten(12).text = pzn$
            SQLStr$ = "SELECT * FROM TAXE WHERE PZN = " + pzn$
            Set TaxeRec = TaxeDB.OpenRecordset(SQLStr$)
            If (TaxeRec.EOF = False) Then
                txtStammdaten(11).text = Format(TaxeRec!menge, "0")
            End If
            EditAktiv% = True
        End If
    End If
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

'cmdOk(0).Value = True

Call DefErrPop
End Sub

Private Sub flxarbeit_GotFocus(index As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("flxarbeit_GotFocus")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
Select Case DefErrAnswer(Err.Source, Err.Number, Err.Description, DefErrModul)
Case vbRetry
  Resume
Case vbIgnore
  Resume Next
End Select
End
DefErrEnd:
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!

'Call AuswahlKurzInfo
'
'With flxarbeit(index)
'    .HighLight = flexHighlightAlways
'    .col = 0
'    .ColSel = .Cols - 1
'End With

Call DefErrPop
End Sub

Private Sub flxarbeit_KeyPress(index As Integer, KeyAscii As Integer)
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

'If (KeyAscii = vbKeySpace) Then
'End If

Call DefErrPop
End Sub

Private Sub flxarbeit_LostFocus(index As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("flxarbeit_LostFocus")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
Select Case DefErrAnswer(Err.Source, Err.Number, Err.Description, DefErrModul)
Case vbRetry
  Resume
Case vbIgnore
  Resume Next
End Select
End
DefErrEnd:
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!

'With flxarbeit(index)
'    .HighLight = flexHighlightNever
'End With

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
    
'If (picToolTip.Visible = True) Then
'    picToolTip.Visible = False
'End If
'
''If ((flxarbeit(0).Visible = True) And (KeinRowColChange% = False)) Then
'If (KeinRowColChange% = False) And (HochfahrenAktiv% = False) Then
'    Call AuswahlKurzInfo
'    flxInfo(0).row = 0
'    flxInfo(0).col = 0
'End If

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

Private Sub flxQuittieren_DblClick()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("flxQuittieren_DblClick")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
Select Case DefErrAnswer(Err.Source, Err.Number, Err.Description, DefErrModul)
Case vbRetry
  Resume
Case vbIgnore
  Resume Next
End Select
End
DefErrEnd:
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!

With flxQuittieren
    txtStammdaten(9).text = .TextMatrix(.row, 0)
    EditAktiv% = True
    .Visible = False
    If (.tag = "0") Then
        txtStammdaten(14).SetFocus
    Else
        txtStammdaten3(6).text = txtStammdaten(9).text
        txtStammdaten3(15).SetFocus
    End If
End With

Call DefErrPop
End Sub

Private Sub flxStammdaten2_DblClick(index As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("flxStammdaten2_DblClick")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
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

If (TypeOf ActiveControl Is TextBox) Then
    If (ActiveControl.Name <> txtAuswahl(0).Name) Then
        If (KeyCode = vbKeyDelete) Or (KeyCode = vbKeyBack) Then
            If (ActiveControl.Locked = 0) Then
                EditAktiv% = True
            End If
        End If
    End If
End If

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

INI_DATEI = CurDir + "\winop.ini"
   
'SetMinMax Me, Screen.Width / 2, Screen.Height / 2, Screen.Width, Screen.Height
Me.WindowState = vbMaximized
'wpara.SetFormMinMax Me.hwnd

With picSave
    .Left = 0
    .Top = 0
    .Width = ScaleWidth
    .Height = ScaleHeight
    .ZOrder 0
    .Visible = True
End With

h$ = "1717"
Call wpara.InitEndSub(Me)
Set opToolbar = New clsToolbar
Call opToolbar.InitToolbar(Me, INI_DATEI, INI_SECTION, h$)

If (StammdatenModus% = 0) Then
    Caption = "Stammdaten Artikel"
Else
    Caption = "Stammdaten Hilfstaxe"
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

'''''''''''''''
AnzLblHeader% = 2

Load lblHeader(1)
Load lblHeaderWert(1)

lblHeader(0).Caption = "&PZN"
lblHeaderWert(0).Caption = String(10, "9")
lblHeader(1).Caption = "&Name"
lblHeaderWert(1).Caption = String(50, "X")



AnzLblAnzahl% = 2

Load lblAnzahl(1)
Load lblAnzahlWert(1)

lblAnzahl(0).Caption = "Artikelstamm"
lblAnzahlWert(0).Caption = String(10, "9")
lblAnzahl(1).Caption = "Statistik"
lblAnzahlWert(1).Caption = String(10, "9")

AnzLblAuswahl% = 1

For i% = 1 To (AnzLblAuswahl% - 1)
    Load lblAuswahl(i%)
    lblAuswahl(i%).TabIndex = txtAuswahl(i% - 1).TabIndex + 1
    lblAuswahl(i%).Visible = True
    Load txtAuswahl(i%)
    txtAuswahl(i%).TabIndex = lblAuswahl(i%).TabIndex + 1
    txtAuswahl(i%).Visible = True
Next i%
lblAuswahl(0).Caption = "&Name/PZN"
'lblAuswahl(1).Caption = "&Name"
'lblAuswahl(2).Caption = "Adre&sse"
'lblAuswahl(3).Caption = "Auswahl&Kz"

For i% = 0 To 3
    txtHeader(i%).Visible = False
    If (i% = 0) Then
        txtHeader(i%).TabIndex = lblHeader(0).TabIndex + 1
        lblHeader(1).TabIndex = txtHeader(i%).TabIndex + 1
    Else
        txtHeader(i%).TabIndex = lblHeader(1).TabIndex + i%
    End If
Next i%

For i% = 1 To 1
    Load lblSection(i%)
Next i%
For i% = 1 To 2
    Load lblSection2(i%)
Next i%
For i% = 1 To 3
    Load lblSection3(i%)
Next i%
For i% = 1 To 2
    Load lblSection7(i%)
Next i%

If (para.Land = "A") Then
    lblStammdaten(8).Caption = "VerlagsNr"
    lblStammdaten(11).Caption = "&Menge"
    lblStammdaten(12).Caption = "&PZN"
End If

For i% = 0 To 14
    h$ = " " + lblStammdaten(i%).Caption
    lblStammdaten(i%).Caption = h$
Next i%
For i% = 0 To 14
    h$ = " " + lblStammdaten2(i%).Caption
    lblStammdaten2(i%).Caption = h$
Next i%
For i% = 0 To 5
    h$ = " " + lblStammdaten3(i%).Caption
    lblStammdaten3(i%).Caption = h$
Next i%
For i% = 0 To 23
    h$ = " " + lblStammdaten7(i%).Caption
    lblStammdaten7(i%).Caption = h$
Next i%


With cboStammdaten3(0)
    .AddItem ""
    .AddItem "Abreiss"
    .AddItem "Fix"
    .AddItem "Preis"
End With
With cboStammdaten3(1)
    Call EinlesenLieferanten
    For i% = 1 To AnzLiefNamen%
        .AddItem LiefNamen$(i% - 1)
    Next i%
End With



Call wpara.InitFont(Me)
Call HoleIniWerte


Call InitDateiButtons

Call InitAnimation

Font.Name = wpara.FontName(1)
Font.Size = wpara.FontSize(1)

Call InitTextControls

PhCareTypen$(0) = "Text (1)"
PhCareTypen$(1) = "Zahl (2)"
PhCareTypen$(2) = "Datum (3)"
PhCareTypen$(3) = "Erinnerung (4)"
PhCareTypen$(4) = "Uhrzeit (5)"


NnEkTypen$(0) = "0  MakeNNEK (vorbelegt mit AEP)"
NnEkTypen$(1) = "1  Produktpalette"
NnEkTypen$(2) = "2  GH-Angebot"
NnEkTypen$(3) = "3  KEIN Rabatt (Ausnahmentabelle)"
NnEkTypen$(4) = "4  Rabatt laut Rabattabelle"
NnEkTypen$(5) = "5  manuelle Eingabe"
NnEkTypen$(6) = "9  AEP (weder Analysengenerator noch IMS)"
NnEkTypen$(7) = "23 GH-Angebot, KEIN Rabatt (Ausnahmentabelle)"
NnEkTypen$(8) = "24 GH-Angebot, Rabatt laut Rabattabelle"
 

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
If (InfoBereich%) Then
    opBereich.InfoAnzZeilen = InfoMain.AnzInfoZeilen
Else
    opBereich.InfoAnzZeilen = 0
End If
opBereich.AnzahlButtons = -2

mnuZusatzInfo.Checked = ArtikelStatistik%
mnuInfoBereich.Checked = InfoBereich%
mnuUeberschriften.Checked = Ueberschriften%

ProgrammModus% = 0

flxarbeit(0).Visible = False
flxInfo(0).Visible = True

'mnuBearbeitenLayout.Enabled = False

'mnuZusatzInfo.Enabled = False

mnuCave.Enabled = CaveOk%

        
mnuDruckenInd(4).Enabled = False
If (para.Land = "D") Then
    TaxeDir$ = para.TaxeLw + ":\taxe"
    VorabTaxeDir$ = TaxeDir$ + "\NEUTAXE"

    h$ = VorabTaxeDir$ + "\teurer.txt"
    If (Dir(h$) = "") Then
        h$ = TaxeDir$ + "\teurer.txt"
    End If
    mnuDruckenInd(4).Enabled = (Dir(h$) <> "")
End If
        
mnuBearbeitenZusatzInd(0).Caption = "Artikeldaten &übernehmen"
mnuBearbeitenZusatzInd(0).Enabled = False
    
'Load mnuBearbeitenZusatz(1)
'mnuBearbeitenZusatz(1).Caption = "Alle Artikel ab &BM " + Trim(frmArtStammdaten.txtStammdaten3(0).Text) + " zuordnen"
'mnuBearbeitenZusatz(1).Enabled = True

HochfahrenAktiv% = False
picBack(0).Visible = True

tmrStart.Enabled = False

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
'
'With flxarbeit(0)
'    Font.Bold = True
'    .ColWidth(0) = 0
'    .ColWidth(1) = TextWidth("X")
'    .ColWidth(2) = 0
'    .ColWidth(3) = 0
'    .ColWidth(4) = TextWidth("XXXXXX")
'    .ColWidth(5) = TextWidth("XXX")
'    .ColWidth(6) = TextWidth("XXXXXXX")
'    .ColWidth(7) = TextWidth("99999.99 ")
'    .ColWidth(8) = TextWidth("99999.99 ")
'    .ColWidth(9) = TextWidth("99999.99 ")
'    .ColWidth(10) = TextWidth("99999.99 ")
'    .ColWidth(11) = wpara.FrmScrollHeight   '+ 2 * wpara.FrmBorderHeight
'    Font.Bold = False
'
'    spBreite% = 0
'    For i% = 1 To .Cols - 1
'        If (.ColWidth(i%) > 0) Then
'            .ColWidth(i%) = .ColWidth(i%) + TextWidth("X")
'        End If
'        spBreite% = spBreite% + .ColWidth(i%)
'    Next i%
'    If (spBreite% > .Width) Then
'        spBreite% = .Width
'    End If
'    .ColWidth(3) = .Width - spBreite%
'End With
'
'With picProgress
'    .Left = flxarbeit(0).Width / 4
'    .Top = flxarbeit(0).Height / 2
'    .Width = flxarbeit(0).Width / 2
'    .Height = .TextHeight("99 %") + 180
'End With
'
With flxInfo(0)
    sp& = .Width / 6    '8
    .ColWidth(0) = 0    '2 * sp&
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
Dim i%, x%, Y%, yDiff%, TxtHe%

TxtHe% = txtAuswahl(0).Height
yDiff% = (TxtHe% - lblAuswahl(0).Height) / Screen.TwipsPerPixelY
yDiff% = (yDiff% \ 2) * Screen.TwipsPerPixelY

For i% = 0 To (AnzLblAuswahl% - 1)
    txtAuswahl(i%).Width = TextWidth(String(20, "X")) + 90
Next i%


With lblAuswahl(0)
    .Left = wpara.LinksX
    .Top = wpara.TitelY
End With
With txtAuswahl(0)
    .Left = lblAuswahl(0).Left + lblAuswahl(0).Width + 150
    .Top = lblAuswahl(0).Top - yDiff%
End With
'For i% = 1 To 1
'    With lblAuswahl(i%)
'        .Left = lblAuswahl(0).Left
'        .Top = lblAuswahl(i% - 1).Top + lblAuswahl(i% - 1).Height + 75
'    End With
'    With txtAuswahl(i%)
'        .Left = txtAuswahl(0).Left
'        .Top = lblAuswahl(i%).Top + yDiff%
'    End With
'Next i%
'
'With lblAuswahl(2)
'    .Left = txtAuswahl(0).Left + txtAuswahl(0).Width + 900
'    .Top = lblAuswahl(0).Top
'End With
'With txtAuswahl(2)
'    .Left = lblAuswahl(2).Left + lblAuswahl(3).Width + 150
'    .Top = lblAuswahl(2).Top + yDiff%
'End With
'For i% = 3 To 3
'    With lblAuswahl(i%)
'        .Left = lblAuswahl(2).Left
'        .Top = lblAuswahl(i% - 1).Top + lblAuswahl(i% - 1).Height + 75
'    End With
'    With txtAuswahl(i%)
'        .Left = txtAuswahl(2).Left
'        .Top = lblAuswahl(i%).Top + yDiff%
'    End With
'Next i%


With lblHeader(0)
    .Left = lblAuswahl(0).Left
    .Top = lblAuswahl(0).Top
End With
For i% = 1 To (AnzLblHeader% - 1)
    With lblHeader(i%)
        .Left = lblHeader(i% - 1).Left
        .Top = lblHeader(i% - 1).Top + TxtHe%
    End With
Next i%

With lblHeaderWert(0)
    .Left = lblHeader(0).Left + lblHeader(0).Width + 900
    .Top = lblHeader(0).Top
End With
For i% = 1 To (AnzLblHeader% - 1)
    With lblHeaderWert(i%)
        .Left = lblHeaderWert(i% - 1).Left
        .Top = lblHeaderWert(i% - 1).Top + TxtHe%
    End With
Next i%

With txtHeader(0)
    .Top = lblHeader(0).Top - yDiff%
    .Left = lblHeaderWert(0).Left
End With

For i% = 1 To 3
    txtHeader(i%).Top = lblHeader(1).Top - yDiff%
Next i%
txtHeader(1).Left = lblHeaderWert(1).Left
For i% = 2 To 3
    txtHeader(i%).Left = txtHeader(i% - 1).Left + txtHeader(i% - 1).Width + (60 * wpara.BildFaktor)
Next i%



With lblAnzahlWert(0)
    .Left = Me.ScaleWidth - wpara.LinksX - .Width
    .Top = lblAuswahl(0).Top
End With
For i% = 1 To (AnzLblAnzahl% - 1)
    With lblAnzahlWert(i%)
        .Left = lblAnzahlWert(i% - 1).Left
        .Top = lblAnzahlWert(i% - 1).Top + lblAnzahlWert(i% - 1).Height + 45
    End With
Next i%

With lblAnzahl(0)
    .Left = lblAnzahlWert(0).Left - .Width - 150
    .Top = lblAuswahl(0).Top
End With
For i% = 1 To (AnzLblAnzahl% - 1)
    With lblAnzahl(i%)
        .Left = lblAnzahl(i% - 1).Left
        .Top = lblAnzahl(i% - 1).Top + lblAnzahl(i% - 1).Height + 45
    End With
Next i%



With tabStammdaten
    .Left = wpara.LinksX
    .Top = lblHeader(AnzLblHeader% - 1).Top + lblHeader(AnzLblHeader% - 1).Height + wpara.TitelY
    .Width = flxarbeit(0).Width
    .Height = flxarbeit(0).Top + flxarbeit(0).Height - .Top
End With

With fmeStammdaten(0)
    .Left = wpara.LinksX
    .Top = (450 * wpara.BildFaktor)
    .Width = tabStammdaten.Width - 3 * wpara.LinksX
    .Height = tabStammdaten.Height - (600 * wpara.BildFaktor)
    .Caption = ""
End With
For i% = 1 To 6
    With fmeStammdaten(i%)
        .Left = fmeStammdaten(0).Left
        .Top = fmeStammdaten(0).Top
        .Width = fmeStammdaten(0).Width
        .Height = fmeStammdaten(0).Height
        .Caption = ""
    End With
Next i%

Call RefreshTabControls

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

For i% = 0 To (AnzLblAuswahl% - 1)
    lblAuswahl(i%).BackColor = wpara.FarbeArbeit
Next i%

For i% = 0 To (AnzLblHeader% - 1)
    lblHeader(i%).BackColor = wpara.FarbeArbeit
    lblHeaderWert(i%).BackColor = wpara.FarbeArbeit
Next i%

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

If (StammdatenPzn$ <> "") Then
    Call InfoMain.ZeigeInfoBereich(StammdatenPzn$, True)
    'If (ActiveControl.Name <> flxInfo(0).Name) Then
    '    Call ZeigeInfoBereichAdd(0)
    'End If
End If

flxInfo(0).row = iRow%
flxInfo(0).col = iCol%

If (opBereich.InfoZusatz) Then
    Call ZeigeInfoZusatz(StammdatenPzn$)
End If

'FabsErrf% = ass.IndexSearch(0, pzn$, FabsRecno&)
'If (FabsErrf% = 0) Then
'    mnuBearbeitenInd(MENU_SF5).Enabled = True
'Else
'    mnuBearbeitenInd(MENU_SF5).Enabled = False
'End If
'cmdToolbar(12).Enabled = mnuBearbeitenInd(MENU_SF5).Enabled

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

If (CheckÄnderung%) Then
    Call ProgrammEnde
Else
    Cancel = True
End If

Call DefErrPop
End Sub

Private Sub Form_Unload(Cancel As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("Form_Unload")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
Select Case DefErrAnswer(Err.Source, Err.Number, Err.Description, DefErrModul)
Case vbRetry
  Resume
Case vbIgnore
  Resume Next
End Select
End
DefErrEnd:
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!

'SetWindowLong frmArtStamm.hwnd, GWL_WNDPROC, OldWinProc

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
Dim l&, lErg&
Dim pzn$, txt$, mErg$, h$

Select Case index
    Case MENU_F2
        If (ProgrammModus% = 1) Then
            If (ActiveControl.Name = flxInfo(0).Name) Then
                Call InfoMain.InsertInfoBelegung(flxInfo(0).row)
                opBereich.InfoAnzZeilen = InfoMain.AnzInfoZeilen
                Call opBereich.RefreshBereich
                Call AuswahlKurzInfo
            End If
        ElseIf (txtAuswahl(0).Visible) Then
            Call StammdatenBefuellen(True, False)
        ElseIf (ArtikelAufLagernehmen%) Then
            Call DisableAuswahl(True)
            If (ArtikelAusMerkzettel%) Then
                Call HoleArtikelAusMerkzettel
                ArtikelAusMerkzettel% = 0
            End If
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
            Call ArtikelLöschen(StammdatenPzn$)
        End If
        
    Case MENU_F6
'        Me.PopupMenu mnuDrucken, 0, 0, 0
        SendKeys "%DD", True
    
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
            txt$ = RTrim$(lblHeaderWert(1).Caption)
            Call ZusatzFenster(ZUSATZ_ARTIKEL, StammdatenPzn$, txt$)
        End If
    
    Case MENU_SF2
            txt$ = RTrim$(lblHeaderWert(1).Caption)
            Call AnzeigeFenster(TEXT_BESTELLSTATUS, StammdatenPzn$, txt$)
    
    Case MENU_SF3
        frmBestellung.Show 1
    
    Case MENU_SF4
        LagerBew.OpenDatei
        frmLagerBew.Show 1
        LagerBew.CloseDatei
    
    Case MENU_SF5
        Call ZeigeStatistik(StammdatenPzn$)
        
    Case MENU_SF6
        If (para.Land = "D") Then
            frmAufTab.Show 1
        Else
            KpKalk% = 0
            If (tabStammdaten.Enabled) Then
                If (tabStammdaten.Tab = 1) And (Ssatz& > 0) Then
                    KpKalk% = True
                End If
            End If
            If (KpKalk%) Then
                frmEsvdaAuf.Show 1
                If (EsvdaErg%) Then
                    EditAktiv% = True
                End If
            Else
                frmPreisKalkA.Show 1
            End If
        End If
    
    Case MENU_SF7
        lErg& = HtmlHelp(0, para.TaxeLw + ":\taxe\prodinfo.chm::/P" + StammdatenPzn$ + ".htm>2", HH_DISPLAY_TOC, 0)
    
    Case MENU_SF8
'        If (index = MENU_SF6) Then
'            txt$ = "G"
'        ElseIf (index = MENU_SF7) Then
'            txt$ = "I"
'        Else
            txt$ = "!"
'        End If
        txt$ = txt$ + StammdatenPzn$
        mErg$ = Matchcode(6, pzn$, txt$, True, True, True)
        If (mErg$ <> "") Then
            If (CheckÄnderung% = 0) Then
                Call DefErrPop: Exit Sub
            End If
            StammdatenPzn$ = pzn$
            Call StammdatenBefuellen
        End If
        
    Case MENU_SF9
        txtAuswahl(i%).text = LastTxt$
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

Private Sub mnuLagerstand_Click()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("mnuLagerstand_Click")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
Select Case DefErrAnswer(Err.Source, Err.Number, Err.Description, DefErrModul)
Case vbRetry
  Resume
Case vbIgnore
  Resume Next
End Select
End
DefErrEnd:
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!

With tabStammdaten
    If (.TabEnabled(2)) Then
        Call TabDisable
        .Tab = 2
        Call TabEnable(.Tab)
        txtStammdaten3(13).SetFocus
    End If
End With

Call DefErrPop
End Sub

Private Sub mnuAVP_Click()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("mnuAVP_Click")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
Select Case DefErrAnswer(Err.Source, Err.Number, Err.Description, DefErrModul)
Case vbRetry
  Resume
Case vbIgnore
  Resume Next
End Select
End
DefErrEnd:
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!

With tabStammdaten
    If (.TabEnabled(1)) Then
        Call TabDisable
        .Tab = 1
        Call TabEnable(.Tab)
        txtStammdaten2(4).Enabled = True
        txtStammdaten2(4).SetFocus
    End If
End With

Call DefErrPop
End Sub

Private Sub mnuArtikelInfo_Click()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("mnuArtikelInfo_Click")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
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

With tabStammdaten
    If (.TabEnabled(0)) Then
        Call TabDisable
        .Tab = 0
        Call TabEnable(.Tab)
        For i% = 0 To 14
            txtStammdaten(i%).Locked = 0
        Next i%
        txtStammdaten(0).SetFocus
    End If
End With

Call DefErrPop
End Sub

Private Sub mnuCave_Click()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("mnuCave_Click")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
Select Case DefErrAnswer(Err.Source, Err.Number, Err.Description, DefErrModul)
Case vbRetry
  Resume
Case vbIgnore
  Resume Next
End Select
End
DefErrEnd:
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!

Call ZeigeWinCave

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
Dim ok%
Dim pzn$, txt$, sErg$

SrcPzn$ = StammdatenPzn$
SrcTxt$ = txtHeader(0) + "  -  " + Trim(txtHeader(1)) + "  " + txtHeader(2) + " " + txtHeader(3)
sErg$ = Matchcode(StammdatenModus%, pzn$, txt$, False, True, True)
If (sErg$ <> "") Then
    StammdatenPzn$ = pzn$
    Call StammdatenBefuellen
    
    ok% = True
    If (Asatz& <= 0) Or (Ssatz& <= 0) Then
        ok% = 0
        ArtikelAusMerkzettel% = 0
        frmInStamm.Show 1
        If (Asatz& > 0) And (Ssatz& > 0) Then
            If (StammdatenSpeichern%) Then
                ok% = True
            End If
        End If
    End If
    If (ok%) Then
        frmCopyStat.Show 1
    Else
        Call MsgBox("Übernahme der Artikeldaten abgebrochen!", vbInformation)
    End If
End If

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

If (CheckÄnderung%) Then
'    Call ProgrammEnde
    Unload Me
End If

Call DefErrPop
End Sub

Private Sub mnuDruckenInd_Click(index As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("mnuDruckenInd_Click")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
Select Case DefErrAnswer(Err.Source, Err.Number, Err.Description, DefErrModul)
Case vbRetry
  Resume
Case vbIgnore
  Resume Next
End Select
End
DefErrEnd:
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Dim i%, ind%, Einzel%

If (index = 0) Then
    Call InfoTexteAusdruck
ElseIf (index < 3) Then
    KontrollenModus% = index - 1
    frmVerfall.Show 1
ElseIf (index = 3) Then
    frmMerkzettel.Show 1
    If (StammdatenPzn$ <> "") Then
        txtAuswahl(0).text = StammdatenPzn$
        Call StammdatenBefuellen(True, True)
    End If
ElseIf (index = 4) Then
    frmTeurer.Show 1
End If

Call DefErrPop
End Sub

Private Sub mnuIntegritaetInd_Click(index As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("mnuIntegritaetInd_Click")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
Select Case DefErrAnswer(Err.Source, Err.Number, Err.Description, DefErrModul)
Case vbRetry
  Resume
Case vbIgnore
  Resume Next
End Select
End
DefErrEnd:
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!

KontrollenModus% = 2
IntegritaetModus% = index
frmIntegritaet.Show 1

If (IntegritaetReorg%) Then
    If (IntegritaetModus% = 0) Then
        ast.Reorg
    Else
        ass.Reorg
    End If
End If


Call DefErrPop
End Sub

Private Sub mnuKontrollenInd_Click(index As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("mnuKontrollenInd_Click")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
Select Case DefErrAnswer(Err.Source, Err.Number, Err.Description, DefErrModul)
Case vbRetry
  Resume
Case vbIgnore
  Resume Next
End Select
End
DefErrEnd:
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!

KontrollenModus% = index
frmVerfall.Show 1

Call DefErrPop
End Sub

Private Sub mnuReorgInd_Click(index As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("mnuReorgInd_Click")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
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

'Call StartAnimation(Me, "Indizes werden erstellt ...")

If (index = 0) Then
    Call ast.Reorg
ElseIf (index = 1) Then
    Call ass.Reorg
ElseIf (index = 2) Then
    Call nnek.Reorg
ElseIf (index = 3) Then
    MerkzettelDB.Close
    Call Merkzettel.Reorg
    erg% = OpenCreateMerkzettelDB%
ElseIf (index = 4) Then
    Call hTaxe.Reorg(True, "RW")
Else
    Call arttext.Reorg
End If

'Call StopAnimation(Me)

Call DefErrPop
End Sub

Private Sub mnuOptionen_Click()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("mnuOptionen_Click")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
Select Case DefErrAnswer(Err.Source, Err.Number, Err.Description, DefErrModul)
Case vbRetry
  Resume
Case vbIgnore
  Resume Next
End Select
End
DefErrEnd:
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!

frmOptionen.Show 1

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
Dim i%, Vollbild%
Dim l&, lVal&
Dim h$, Key$

'Me.WindowState = vbMaximized

Me.Width = 640 * Screen.TwipsPerPixelX
Me.Height = 600 * Screen.TwipsPerPixelY

Vollbild% = 0
For i% = 0 To 3
    If (i% = 0) Then
        Key$ = "StartX"
    ElseIf (i% = 1) Then
        Key$ = "StartY"
    ElseIf (i% = 2) Then
        Key$ = "BreiteX"
    Else
        Key$ = "HoeheY"
    End If
    h$ = Right$(String(10, "0") + Format(100000, "0"), 10)
    l& = GetPrivateProfileString(INI_SECTION, Key$, h$, h$, 11, INI_DATEI)
    h$ = Left$(h$, l&)
    lVal& = Val(h$)
    If (lVal& > 30000) Or (lVal& < 0) Then
        Vollbild% = True
        Exit For
    End If
Next i%

If (Vollbild%) Then
    Me.WindowState = vbMaximized
Else
    h$ = "00000"
    l& = GetPrivateProfileString(INI_SECTION, "StartX", h$, h$, 6, INI_DATEI)
    h$ = Left$(h$, l&)
    lVal& = Val(h$)
    Me.Left = lVal&
    
    lVal& = 75
    h$ = Format(lVal&, "00000")
    l& = GetPrivateProfileString(INI_SECTION, "StartY", h$, h$, 6, INI_DATEI)
    h$ = Left$(h$, l&)
    lVal& = Val(h$)
    Me.Top = lVal&
    
    lVal& = Me.Width
    h$ = Format(lVal&, "00000")
    l& = GetPrivateProfileString(INI_SECTION, "BreiteX", h$, h$, 6, INI_DATEI)
    h$ = Left$(h$, l&)
    lVal& = Val(h$)
    If (Me.Left + lVal& > wpara.WorkAreaWidth) Then
        Me.WindowState = vbMaximized
    Else
        Me.Width = lVal&
    
        lVal& = Me.Height
        h$ = Format(lVal&, "00000")
        l& = GetPrivateProfileString(INI_SECTION, "HoeheY", h$, h$, 6, INI_DATEI)
        h$ = Left$(h$, l&)
        lVal& = Val(h$)
        If (Me.Top + lVal& > wpara.WorkAreaHeight) Then
            Me.WindowState = vbMaximized
        Else
            Me.Height = lVal&
        End If
    End If
End If


h$ = "N"
l& = GetPrivateProfileString(INI_SECTION, "ArtikelStatistik", "N", h$, 2, INI_DATEI)
h$ = Left$(h$, l&)
If (h$ = "J") Then
    ArtikelStatistik% = True
Else
    ArtikelStatistik% = False
End If
    
'ArtikelStatistik% = False

h$ = "J"
l& = GetPrivateProfileString(INI_SECTION, "InfoBereich", "J", h$, 2, INI_DATEI)
h$ = Left$(h$, l&)
If (h$ = "J") Then
    InfoBereich% = True
Else
    InfoBereich% = False
End If
    
h$ = "J"
l& = GetPrivateProfileString(INI_SECTION, "Ueberschriften", "J", h$, 2, INI_DATEI)
h$ = Left$(h$, l&)
If (h$ = "J") Then
    Ueberschriften% = True
Else
    Ueberschriften% = False
End If
    
h$ = "0"
l& = GetPrivateProfileString(INI_SECTION, "StartKarteireiter", "0", h$, 2, INI_DATEI)
StartKarteiReiter% = Val(Left$(h$, l&))
    
h$ = "1000"
l& = GetPrivateProfileString(INI_SECTION, "MaxArtikelListeSize", "1000", h$, 5, INI_DATEI)
MaxArtikelListeSize% = Val(Left$(h$, l&))
    
Call DefErrPop
End Sub

Sub SpeicherIniWerte()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("SpeicherIniWerte")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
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

l& = WritePrivateProfileString(INI_SECTION, "StartKarteireiter", Str$(StartKarteiReiter%), INI_DATEI)
l& = WritePrivateProfileString(INI_SECTION, "MaxArtikelListeSize", Str$(MaxArtikelListeSize%), INI_DATEI)
    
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
    Call wpara.InitFont(frmArtStamm)
    Call opBereich.ResizeWindow

    frmArtStamm.flxarbeit(0).Rows = 1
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
Dim l&
Dim h$

If (mnuInfoBereich.Checked) Then
    mnuInfoBereich.Checked = False
Else
    mnuInfoBereich.Checked = True
End If

'opBereich.InfoZusatz = mnuZusatzInfo.Checked

If (mnuInfoBereich.Checked) Then
    h$ = "J"
    opBereich.InfoAnzZeilen = InfoMain.AnzInfoZeilen
Else
    h$ = "N"
    opBereich.InfoAnzZeilen = 0
End If
l& = WritePrivateProfileString(INI_SECTION, "InfoBereich", h$, INI_DATEI)

opBereich.RefreshBereich

Call DefErrPop
End Sub

Private Sub mnuUeberschriften_Click()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("mnuUeberschriften_Click")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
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

If (mnuUeberschriften.Checked) Then
    mnuUeberschriften.Checked = False
Else
    mnuUeberschriften.Checked = True
End If
Ueberschriften% = mnuUeberschriften.Checked

'opBereich.InfoZusatz = mnuZusatzInfo.Checked

If (mnuUeberschriften.Checked) Then
    h$ = "J"
Else
    h$ = "N"
End If
l& = WritePrivateProfileString(INI_SECTION, "Ueberschriften", h$, INI_DATEI)

opBereich.RefreshBereich

Call DefErrPop
End Sub

Private Sub tabStammdaten_Click(PreviousTab As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("tabStammdaten_Click")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
Select Case DefErrAnswer(Err.Source, Err.Number, Err.Description, DefErrModul)
Case vbRetry
  Resume
Case vbIgnore
  Resume Next
End Select
End
DefErrEnd:
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
If (tabStammdaten.Visible = False) Then Call DefErrPop: Exit Sub

Call TabDisable
Call TabEnable(tabStammdaten.Tab)

Call DefErrPop
End Sub

Sub StammdatenBefuellen(Optional iNeuerLief% = 0, Optional Merkzettel% = 0)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("StammdatenBefuellen")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
Select Case DefErrAnswer(Err.Source, Err.Number, Err.Description, DefErrModul)
Case vbRetry
  Resume
Case vbIgnore
  Resume Next
End Select
End
DefErrEnd:
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Dim i%, j%, k%, l%, ind%, val2%, iLief%, KuNr%, hInd%
Dim val1&, lColor&
Dim ZuzWert!, avp!, VglWert!
Dim dVal#, avpmin#, avpmax#
Dim h$, h2$, h3$, mKey$, pzn$, NnEkTyp$
Dim c As Control

OrgAlpha$ = ""
OrgMatch$ = ""
OrgEan$ = ""
NeuerLief% = iNeuerLief%
AltAsatz$ = ""
AltSsatz$ = ""
If (para.Land = "D") Then
    Call HoleIniAufschlagsTabelle
    Call HoleIniRundungen
Else
    Call HoleIniPkSchema
End If

With cboStammdaten2(0)
    .Clear
    For i% = 0 To 3
        .AddItem para.Mwst(i%)
    Next i%
End With

With cboStammdaten2(1)
    .Clear
    If (para.Land = "D") Then
        .AddItem "freie Kalkulation  (0)"
        For i% = 0 To (MAX_AUFSCHLAEGE - 2)
            h$ = Str$(i% + 1)
            h$ = ""
            ind% = AufschlagsTabelle(i%).PreisBasis
            If (ind% > 0) Then
                If (ind% = 1) Then
                    h2$ = "NN-AEP"
                ElseIf (ind% = 2) Then
                    h2$ = "Stamm-AEP"
                Else
                    h2$ = "Taxe-AEP"
                End If
                h$ = h$ + h2$ + " + "
                If (AufschlagsTabelle(i%).Aufschlag = 211) Then
                    h2$ = "AMPV"
                Else
                    h2$ = Str$(AufschlagsTabelle(i%).Aufschlag) + "%"
                End If
                h$ = h$ + h2$
                h$ = h$ + "   (" + Format(i% + 1, "0") + ")"
                .AddItem h$
            End If
        Next i%
    Else
        .AddItem " "
        For i% = 1 To 100
            h$ = Trim(PkNamen$(i%))
            If (h$ <> "") Then
                .AddItem h$ + "   (" + Format(i%, "0") + ")"
            End If
        Next i%
    End If
End With

With cboStammdaten7(0)
    .Clear
    For i% = 0 To 3
        .AddItem para.Mwst(i%)
    Next i%
End With



Asatz& = 0
Ssatz& = 0
Nsatz& = 0
Tsatz& = 0
Hsatz& = 0

Aneu% = 0
Sneu% = 0

OrgFap# = 0

flxStammdaten3(1).Rows = 1
flxStammdaten4(0).Rows = 11
flxStammdaten4(1).Rows = 19
'flxStammdaten4(2).Rows = 5
flxStammdaten6(0).Rows = 1
flxStammdaten6(1).Rows = 1

If (NeuerLief%) Then
    pzn$ = Trim(txtAuswahl(0).text)
End If

On Error Resume Next
For Each c In Controls
    If (TypeOf c Is TextBox) Then
        c.text = ""
    ElseIf (TypeOf c Is CheckBox) Or (TypeOf c Is OptionButton) Then
        c.Value = 0
    ElseIf (TypeOf c Is MSFlexGrid) Then
        With c
            For i% = .FixedRows To (.Rows - 1)
                For j% = .FixedCols To (.Cols - 1)
                    .TextMatrix(i%, j%) = ""
                Next j%
            Next i%
        End With
    ElseIf (TypeOf c Is ComboBox) Then
        c.ListIndex = 0
    End If
Next
On Error GoTo DefErr

For i% = 0 To 1
    chkStammdaten2(i%).Value = 0
Next i%
For i% = 0 To 2
    lblStammdatenZusatz2(i%).Caption = ""
    lblStammdatenZusatz2(i%).Visible = False
Next i%
For i% = 0 To 0
    lblStammdatenZusatz7(i%).Caption = ""
    lblStammdatenZusatz7(i%).Visible = False
Next i%

tabStammdaten.TabEnabled(0) = True
tabStammdaten.TabEnabled(1) = True

If (NeuerLief%) Then
'    pzn$ = Trim(txtAuswahl(0).text)
    Call CheckPzn(pzn$)
    If (pzn$ <> "") Then
        FabsErrf% = ast.IndexSearch(0, pzn$, FabsRecno&)
        If (FabsErrf% <> 0) Then
            SQLStr$ = "SELECT * FROM TAXE WHERE PZN = " + pzn$
            Set TaxeRec = TaxeDB.OpenRecordset(SQLStr$)
            FabsErrf% = Abs(TaxeRec.EOF)
        End If
        If (FabsErrf% = 0) Then
            If (Merkzettel%) Then
                NeuerLief% = 0
            Else
                txtAuswahl(0).text = pzn$
                Call DefErrPop: Exit Sub
            End If
        End If
    End If
End If
    
If (NeuerLief%) Then

    If (Merkzettel%) Then
        If (Asatz& = 0) Then
            Asatz& = 1
        End If
        If (Ssatz& = 0) Then
            Ssatz& = 1
        End If
    ElseIf (ArtikelAufLagernehmen% = 0) Then
        Call DefErrPop: Exit Sub
    End If
    
    If (StammdatenModus% > 1) Then
        tabStammdaten.TabEnabled(0) = False
        tabStammdaten.TabEnabled(1) = False
        
        txtStammdaten7(6).text = "2"
        With cboStammdaten7(0)
            .ListIndex = Val(txtStammdaten7(6).text)
        End With
    Else
        If (pzn$ = "") Then
            StammdatenPzn$ = ast.FreiePzn
        Else
            StammdatenPzn$ = pzn$
        End If
    
        If (para.Land = "D") Then
            With txtStammdaten(4)
                .text = "P" + Space$(.MaxLength - 1)
            End With
        End If
        With txtStammdaten(10)
            .text = "9" + Space$(.MaxLength - 1)
        End With
        txtStammdaten2(12).text = "2"
        With cboStammdaten2(0)
            .ListIndex = Val(txtStammdaten2(12).text)
        End With
    End If

Else

    If (StammdatenModus% > 1) And (xVal(StammdatenPzn$) < 0) Then
        FabsRecno& = Abs(xVal(StammdatenPzn$))
        Hsatz& = FabsRecno&
        hTaxe.GetRecord (FabsRecno& + 1)
        StammdatenPzn$ = ""
    Else
        FabsErrf% = ast.IndexSearch(0, StammdatenPzn$, FabsRecno&)
        If (FabsErrf% = 0) Then
            Asatz& = FabsRecno&
            ast.GetRecord (FabsRecno& + 1)
        End If
        
        FabsErrf% = ass.IndexSearch(0, StammdatenPzn$, FabsRecno&)
        If (FabsErrf% = 0) Then
            Ssatz& = FabsRecno&
            ass.GetRecord (FabsRecno& + 1)
            Merkzettel% = 0
        End If
            
        FabsErrf% = nnek.IndexSearch(0, StammdatenPzn$, FabsRecno&)
        If (FabsErrf% = 0) Then
            Nsatz& = FabsRecno&
            nnek.GetRecord (FabsRecno& + 1)
        End If
        
        SQLStr$ = "SELECT * FROM TAXE WHERE PZN = " + StammdatenPzn$
        Set TaxeRec = TaxeDB.OpenRecordset(SQLStr$)
        If (TaxeRec.EOF = False) Then
            Tsatz& = 1
            If (Asatz& = 0) Then
                Call Taxe2ast(StammdatenPzn$)
            End If
        End If
        
        FabsErrf% = hTaxe.IndexSearch(0, StammdatenPzn$, FabsRecno&)
        If (FabsErrf% = 0) Then
            Hsatz& = FabsRecno&
            hTaxe.GetRecord (FabsRecno& + 1)
        End If
        
        If Asatz& > 0 Then Call Ast2String(AltAsatz$)
        
        If Ssatz& > 0 Then Call Ass2String(AltSsatz$)
    End If
    
    If (StammdatenModus% > 1) And (Asatz& = 0) And (Tsatz& = 0) Then
        ast.pzn = ""
        ast.kurz = hTaxe.kurz
        ast.meng = hTaxe.meng
        ast.meh = hTaxe.meh
        tabStammdaten.TabEnabled(0) = False
        tabStammdaten.TabEnabled(1) = False
    End If
        
    txtHeader(0).text = ast.pzn
    txtHeader(1).text = Trim(ast.kurz)
    txtHeader(2).text = Trim(ast.meng)
    txtHeader(3).text = Trim(ast.meh)
    
    OrgAlpha$ = ast.kurz + ast.meng + ast.meh
    
    txtStammdaten(0).text = ast.vc
    txtStammdaten(1).text = ast.gc
    txtStammdaten(2).text = ast.herst
    txtStammdaten(3).text = ast.lic
    txtStammdaten(4).text = ast.rez
    txtStammdaten(5).text = ast.kas
    txtStammdaten(6).text = ast.kasz
    txtStammdaten(7).text = ast.abl
    txtStammdaten(8).text = MachNormGroesse$(ast.zuza)
    txtStammdaten(9).text = ast.Lac
    txtStammdaten(10).text = ast.wg
    
    If (para.Land = "A") Then
        txtStammdaten(8).text = ast.Vnr
        txtStammdaten(13).text = Format(ast.ArtGruppe, "0")
    Else
        txtStammdaten(15).text = Trim(ast.Vnr)
    End If
    
    txtStammdaten2(12).text = ast.mw
    With cboStammdaten2(0)
        .ListIndex = Val(ast.mw)
    End With
    
    If (Tsatz& > 0) Then
        txtStammdaten(11).text = TaxeRec!ATCCode
        txtStammdaten(12).text = TaxeRec!Indikation

        If (para.Land = "D") Then
            h$ = ""
            If (AutIdemOk%) And (TaxeRec!AutIdemNeu > 0&) Then
                SQLStr$ = "SELECT * FROM PZNINDIK WHERE PZN = " + StammdatenPzn$
                Set AutIdemRec = AutIdemDB.OpenRecordset(SQLStr$)
                While Not (AutIdemRec.EOF)
                    h$ = h$ + Format(AutIdemRec!IndikBereichNr, "0") + ","
                    AutIdemRec.MoveNext
                Wend
            End If
            txtStammdaten(13).text = h$
        End If

    
        h$ = ""
        If (TaxeRec!Ek > 0) Then
            h$ = Format$(TaxeRec!Ek / 100, "0.00")
        End If
        txtStammdaten2(0).text = h$
        
        h$ = ""
        If (TaxeRec!VK > 0) Then
            h$ = Format$(TaxeRec!VK / 100, "0.00")
        End If
        txtStammdaten2(1).text = h$
        
        h$ = ""
        If (TaxeRec!FESTBETRAG > 0) Then
            h$ = Format$(TaxeRec!FESTBETRAG / 100, "0.00")
        End If
        txtStammdaten2(2).text = h$
        
        h$ = ""
        If (TaxeRec!ZuzFrei = 0) Then
            ZuzWert! = TaxeRec!ZuzaNeu

            avp! = TaxeRec!VK '/ 100
            If ((TaxeRec!FestKz) And (TaxeRec!FESTBETRAG < avp!)) Then
                VglWert! = TaxeRec!FESTBETRAG
            Else
                VglWert! = avp!
            End If

            If ((VglWert! > 0!) And (ZuzWert! > VglWert!)) Then
                h$ = "VK"
            ElseIf (ZuzWert! > 0) Then
                h$ = Format(ZuzWert! / 100, "0.00")
'                h$ = h$ + " EUR"
            End If
        End If
        txtStammdaten2(6).text = h$
        
        h$ = ""
        hInd% = TaxeRec!ErstattungsFähig
        If (hInd% = 1) Then
            h$ = "(Nachfrage beim Kunden)"
        ElseIf (hInd% = 2) Then
            h$ = "(Für Erw. k.Erstattung)"
        ElseIf (hInd% = 3) Then
            h$ = "(keine Erstattung)"
        End If
        If (h$ <> "") Then
            With lblStammdatenZusatz2(0)
                .Width = fmeSenkrecht(1).Left - .Left
                .Caption = h$
                .Visible = True
            End With
        End If
        
        h$ = ""
        If (TaxeRec!VKalt > 0) Then
            h$ = Format$(TaxeRec!VKalt / 100, "0.00")
        End If
        txtStammdaten2(7).text = h$
        
        h$ = Format$(TaxeRec!lPreisAenderung, "000000")
        h$ = "(Änderung am: " + Left$(h$, 2) + "." + Mid$(h$, 3, 2) + "." + Mid$(h$, 5, 2) + ")"
        If (h$ <> "") Then
            With lblStammdatenZusatz2(1)
                .Width = fmeSenkrecht(1).Left - .Left
                .Caption = h$
                .Visible = True
            End With
        End If
        
        h$ = ""
        If (TaxeRec!EmpfVk > 0) Then
            h$ = Format$(TaxeRec!EmpfVk / 100, "0.00")
        End If
        txtStammdaten2(8).text = h$
        
        h$ = ""
        If (para.Land = "D") And (TaxeRec!KVA > 0) Then
            h$ = Format$(TaxeRec!KVA / 100, "0.00")
        ElseIf (para.Land = "A") Then
            SQLStr$ = "SELECT * FROM FAP WHERE Pzn='" + StammdatenPzn$ + "'"
            Set FapRec = FapDB.OpenRecordset(SQLStr$)
            If (FapRec.RecordCount > 0) Then
                OrgFap# = FapRec!fap
                h$ = Format$(FapRec!fap, "0.00")
            End If
        End If
        txtStammdaten2(9).text = h$
    
        chkStammdaten2(0).Value = TaxeRec!ApoRabattKz
        With chkStammdaten2(1)
            .Value = TaxeRec!HerstRabattKz
            If (.Value) Then
                .Caption = "Hersteller-Rabatt  (" + Format(TaxeRec!HerstRabatt / 100, "0.00") + " EUR)"
            End If
        End With
    
        If (para.Land = "D") Then
            h$ = ""
            If (TaxeRec!HAP > 0) Then
                h$ = Format$(TaxeRec!HAP / 100, "0.00")
            End If
            txtStammdaten2(11).text = h$
        
            If (TaxeRec!HAPspanne > 0) Then
                With lblStammdatenZusatz2(2)
                    .Width = fmeSenkrecht(1).Left - .Left
                    .Caption = "(Spanne: " + Format$(TaxeRec!HAPspanne / 10, "0.0") + "%)"
                    .Visible = True
                End With
            End If
        End If
        
        If (para.Land = "A") Then
            avpmin# = 0
            avpmax# = 0
            FabsErrf% = ZusWv3.IndexSearch(0, StammdatenPzn$, FabsRecno&)
            If (FabsErrf% = 0) Then
                ZusWv3.GetRecord (FabsRecno&)
                avpmin# = xVal(ZusWv3.avpmin)
                avpmax# = xVal(ZusWv3.avpmax)
            End If
            
            h$ = ""
            If (avpmin# > 0#) Then
                h$ = Format(avpmin#, "0.00")
            End If
            txtStammdaten2(7).text = h$
            
            h$ = ""
            If (avpmax# > 0#) Then
                h$ = Format(avpmax#, "0.00")
            End If
            txtStammdaten2(8).text = h$
        End If
    End If
    
    
    If (Asatz& > 0) Then
        h$ = ""
        If (ast.Aep > 0) Then
            h$ = Format$(ast.Aep, "0.00")
        End If
        txtStammdaten2(3).text = h$
        
        h$ = ""
        If (ast.avp > 0) Then
            h$ = Format$(ast.avp, "0.00")
        End If
        txtStammdaten2(4).text = h$
    
        h$ = ""
        If (ast.kp > 0) Then
            h$ = Format$(ast.kp, "0.00")
        End If
        txtStammdaten2(5).text = h$
        
        h$ = ""
        val2% = Val(ast.ka)
        If (val2% > 0) Then
            h$ = Format(val2%, "0")
        End If
        txtStammdaten2(13).text = h$
        
        txtStammdaten5(0).text = ast.kz
        
        If (para.Land = "A") And (Left$(txtStammdaten(10).text, 1) = "3") Then
            txtStammdaten(11).text = ast.meng2
            txtStammdaten(12).text = ast.pzn2
        End If
    End If
        
    
    If (Ssatz& > 0) Then
        OrgEan$ = CheckEan$(ass.ean)
        
        txtStammdaten(14).text = ass.Lac2
        
        h$ = "0"
        val2% = ass.pk
        If (val2% > 0) Then
            h$ = Format(val2%, "0")
        End If
        txtStammdaten2(14).text = h$
        ind% = 0
        With cboStammdaten2(1)
            h$ = "(" + h$ + ")"
            For i% = 0 To (.ListCount - 1)
                If (InStr(.List(i%), h$) > 0) Then
                    ind% = i%
                    Exit For
                End If
            Next i%
            .ListIndex = ind%
        End With
    
    
        txtStammdaten3(0).text = ass.ean
        txtStammdaten3(1).text = ass.halt
        txtStammdaten3(2).text = ass.pp
        txtStammdaten3(3).text = sDate(ass.abl1)
        txtStammdaten3(4).text = sDate(ass.abl2)
        txtStammdaten3(5).text = sDate(ass.anlage)
    
        
        With flxStammdaten6(0)
            h$ = "Max"
            h$ = h$ + vbTab + Format(ass.tplatz, "0")
            For i% = 0 To 3
                If (ass.Max(i%) > 128) Then
                    h$ = h$ + vbTab + Format(ass.Max(i%) - 256, "0")
                Else
                    h$ = h$ + vbTab + Format(ass.Max(i%), "0")
                End If
            Next i%
            .AddItem h$
            flxStammdaten3(1).AddItem h$
        
            h$ = "Lagerstand"
            h$ = h$ + vbTab + Format(ass.tlager, "0")
            For i% = 0 To 3
                If (ass.akt(i%) > 128) Then
                    h$ = h$ + vbTab + Format(ass.akt(i%) - 256, "0")
                Else
                    h$ = h$ + vbTab + Format(ass.akt(i%), "0")
                End If
            Next i%
            .AddItem h$
            flxStammdaten3(1).AddItem h$
        
            h$ = "MM"
            h$ = h$ + vbTab + Format(ass.tmm, "0")
            For i% = 0 To 3
                If (ass.min(i%) > 128) Then
                    h$ = h$ + vbTab + Format(ass.min(i%) - 256, "0")
                Else
                    h$ = h$ + vbTab + Format(ass.min(i%), "0")
                End If
            Next i%
            .AddItem h$
            flxStammdaten3(1).AddItem h$
        End With
        
        
        With flxStammdaten6(1)
            h$ = "Max"
            h$ = h$ + vbTab + Format(ass.fplatz, "0")
            .AddItem h$
        
            h$ = "Lagerstand"
            h$ = h$ + vbTab + Format(ass.flager, "0")
            .AddItem h$
        
            h$ = "MM"
            h$ = h$ + vbTab + Format(ass.fmm, "0")
            .AddItem h$
        End With
        
        
        txtStammdaten3(6).text = ast.Lac
        
        txtStammdaten3(7).text = Format(ass.bm, "0")
        txtStammdaten3(8).text = Format(ass.mm, "0")
        txtStammdaten3(9).text = Format(ass.vbm, "0")
        txtStammdaten3(10).text = Format(ass.vmm, "0")
        txtStammdaten3(11).text = Format(ass.opt, "0.00")
        
        txtStammdaten3(12).text = Format(ass.Lief, "0")
        
        txtStammdaten3(13).text = Format(ass.poslag, "0")
        
        txtStammdaten3(14).text = ast.wg
        txtStammdaten3(15).text = ass.Lac2
        txtStammdaten3(16).text = ass.RowaUeberLagerKz
    
        h$ = Trim$(ass.pp)
        txtStammdaten3(2).text = h$
        ind% = 0
        With cboStammdaten3(0)
            For i% = 0 To (.ListCount - 1)
                If (Left$(.List(i%), 1) = h$) Then
                    ind% = i%
                    Exit For
                End If
            Next i%
            .ListIndex = ind%
        End With
    
        h$ = Format(ass.Lief, "0")
        txtStammdaten3(12).text = h$
        ind% = 0
        With cboStammdaten3(1)
            h$ = "(" + h$ + ")"
            For i% = 0 To (.ListCount - 1)
                If (InStr(.List(i%), h$) > 0) Then
                    ind% = i%
                    Exit For
                End If
            Next i%
            .ListIndex = ind%
        End With
    
        flxStammdaten4(2).Rows = 1
        For i% = 4 To 0 Step -1
            h2$ = ""
            Call lif.GetRecord(ass.llief(i%) + 1)
            h$ = lif.kurz
            h$ = Trim$(h$)
            If (h$ <> "") Then
                If (Asc(Left$(h$, 1)) >= 32) Then
                    h$ = h$ + " (" + Mid$(Str$(ass.llief(i%)), 2) + ")"
                    h2$ = h$
                End If
            End If
            
            h$ = sDate(ass.lldat(i%))
            h$ = h$ + vbTab + h2$
            h$ = h$ + vbTab + Format(ass.llrm(i%), "0")
            h$ = h$ + vbTab + Format(ass.llnm(i%), "0")
            flxStammdaten4(2).AddItem h$
        Next i%
        
        With flxStammdaten4(0)
            .Rows = 1
            For i% = 9 To 0 Step -1
                h$ = sDate(ass.vkdat(i%))
                h$ = h$ + vbTab + Format(ass.vkmng(i%), "0")
                .AddItem h$
            Next i%
        End With
        With flxStammdaten4(1)
            .Rows = 1
            For i% = 17 To 0 Step -1
                h$ = sDate(ass.vkmon(i%))
                h$ = h$ + vbTab + Format(ass.vkmmng(i%), "0")
                .AddItem h$
            Next i%
        End With
'        With flxStammdaten4(2)
'            .Rows = 1
'            For i% = 0 To 3
'                h$ = ""
'                h$ = h$ + vbTab + Format(ass.quart(i%), "0")
'                .AddItem h$
'            Next i%
'        End With
    End If
    
    
    If (Nsatz& > 0) Then
        flxStammdaten2(0).Rows = 1
    
        For i% = 0 To 4
            h2$ = ""
            Call lif.GetRecord(nnek.LiefNr(i%) + 1)
            h$ = lif.kurz
            h$ = Trim$(h$)
            If (h$ <> "") Then
                If (Asc(Left$(h$, 1)) >= 32) Then
                    h$ = h$ + " (" + Mid$(Str$(nnek.LiefNr(i%)), 2) + ")"
                    h2$ = h$
                End If
            End If
            
            NnEkTyp$ = Format(nnek.art(i%), "0")
            For j% = 0 To 8
                If (Val(Left$(NnEkTypen$(j%), 2)) = nnek.art(i%)) Then
                    NnEkTyp$ = NnEkTypen$(j%)
                End If
            Next j%
            
            h$ = sDate(nnek.BelegDat(i%))
            h$ = h$ + vbTab + nnek.Beleg(i%)
            h$ = h$ + vbTab + h2$
            h$ = h$ + vbTab + Format(nnek.lm(i%), "0")
            h$ = h$ + vbTab + Format(nnek.rm(i%), "0")
            h$ = h$ + vbTab + NnEkTyp$  'Format(nnek.art(i%), "0")
            h$ = h$ + vbTab + Format(nnek.NNAEP(i%), "0.00")
            flxStammdaten2(0).AddItem h$
        Next i%
    End If
    
    If (Hsatz& > 0) Then
        h$ = ""
        If (hTaxe.Aep > 0) Then
            h$ = Format$(hTaxe.Aep, "0.00")
        End If
        txtStammdaten7(0).text = h$
        
        h$ = ""
        If (hTaxe.avp > 0) Then
            h$ = Format$(hTaxe.avp, "0.00")
        End If
        txtStammdaten7(1).text = h$
    
        h$ = ""
        If (hTaxe.kp > 0) Then
            h$ = Format$(hTaxe.kp, "0.00")
        End If
        txtStammdaten7(2).text = h$
        
        txtStammdaten7(4).text = Format(xVal(hTaxe.Gstufe), "0.000")
        
        h$ = Format(xVal(hTaxe.MinAns), "0")
        txtStammdaten7(5).text = h$
        If (h$ <> "") Then
            With lblStammdatenZusatz7(0)
                .Width = fmeSenkrecht(6).Left - .Left
                .Caption = "( " + Format(GetMindestAnsatz(h$), "0") + " Cent)"
                .Visible = True
            End With
        End If
    
        txtStammdaten7(6).text = hTaxe.mw
        With cboStammdaten7(0)
            .ListIndex = Val(hTaxe.mw)
        End With
    
        txtStammdaten7(7).text = hTaxe.vc
        txtStammdaten7(8).text = hTaxe.vDatum
        txtStammdaten7(9).text = hTaxe.rez
        txtStammdaten7(10).text = hTaxe.kas
        txtStammdaten7(11).text = hTaxe.wg
    
        txtStammdaten7(12).text = hTaxe.ArzneiBuch
        txtStammdaten7(13).text = hTaxe.LichtSchutz
        txtStammdaten7(14).text = hTaxe.SepVen
        txtStammdaten7(15).text = hTaxe.cave
        txtStammdaten7(16).text = hTaxe.aufbew
        txtStammdaten7(17).text = hTaxe.sucht
        txtStammdaten7(18).text = hTaxe.vet
        txtStammdaten7(19).text = hTaxe.gal
        txtStammdaten7(20).text = hTaxe.Status
        txtStammdaten7(21).text = hTaxe.lager1
        txtStammdaten7(22).text = hTaxe.lager2
        txtStammdaten7(23).text = hTaxe.alkohol
        txtStammdaten7(24).text = hTaxe.Abgrenz
        txtStammdaten7(25).text = hTaxe.Gruppe
    End If
        
    
    flxStammdaten5(0).Rows = 1
    If (KunBezugDbOk) Then
        Set KunBezugDB = OpenDatabase("KunBezug.mdb", False, True)
        SQLStr$ = "SELECT * FROM PharmCareMask WHERE PZN = " + StammdatenPzn$
        SQLStr$ = SQLStr$ + " ORDER BY LaufNr"
        Set PhCareRec = KunBezugDB.OpenRecordset(SQLStr$)
        For i% = 1 To 20
            If (PhCareRec.EOF) Then
                Exit For
            End If
            
            h$ = Trim(CheckNullStr(PhCareRec!Bezeichnung))
            h$ = h$ + vbTab + PhCareTypen$(CheckNullLong(PhCareRec!Typ) - 1)
            h$ = h$ + vbTab + Format(CheckNullLong(PhCareRec!Breite), "0")
            h$ = h$ + vbTab + Trim(CheckNullStr(PhCareRec!Default))
            flxStammdaten5(0).AddItem h$
            
            PhCareRec.MoveNext
        Next i%
        KunBezugDB.Close
    Else
        For i% = 1 To 20
            mKey$ = StammdatenPzn$ + Format(i%, "00")
            FabsErrf% = PhCareMask.IndexSearch(0, mKey$, FabsRecno&)
            If (FabsErrf% = 0) Then
                PhCareMask.GetRecord (FabsRecno&)
                h$ = Trim(PhCareMask.text)
                h$ = h$ + vbTab + PhCareTypen$(PhCareMask.ErfTyp - 1)
                h$ = h$ + vbTab + Format(PhCareMask.Breite, "0")
                h$ = h$ + vbTab + Trim(PhCareMask.ErfDef)
                flxStammdaten5(0).AddItem h$
            Else
                Exit For
            End If
        Next i%
    End If
End If

'lblStammdatenZusatz2(0).Visible = False

flxStammdaten4(2).Rows = 6
flxStammdaten5(0).Rows = 10


With flxStammdaten3(1)
    If (.Rows = 1) Then
        .AddItem "Max"
        .AddItem "Lagerstand"
        .AddItem "MM"
    End If
End With
For i% = 0 To 1
    With flxStammdaten6(i%)
        If (.Rows = 1) Then
            .AddItem "Max"
            .AddItem "Lagerstand"
            .AddItem "MM"
        End If
    End With
Next i%
    
lColor& = cmdOk(0).BackColor
For i% = 1 To 7
    fmeStammdaten(i% - 1).BackColor = lColor&
Next i%

Call AuswahlKurzInfo

Call TaxeFachInfo

lblHeaderWert(0).Caption = StammdatenPzn$
If (NeuerLief%) Then
    lblHeaderWert(1).Caption = ""
Else
    h$ = Trim(ast.kurz) + "    " + Trim(ast.meng) + " " + Trim(ast.meh)
    lblHeaderWert(1).Caption = h$
End If

For i% = 1 To 3
    txtHeader(i%).Visible = (Tsatz& = 0) Or ((para.Land = "A") And (Asatz& > 0)) 'or NeuerLief%
Next i%
txtHeader(0).Visible = (StammdatenModus% > 0) And (NeuerLief%)

'Aneu% = NeuerLief%
'Sneu% = NeuerLief%

If (Merkzettel%) Then
    If (Asatz& = 0) Then
        Asatz& = 1
    End If
    If (Ssatz& = 0) Then
        Ssatz& = 1
    End If
End If


Call DisableAuswahl(Merkzettel%)
DoEvents
            
EditAktiv% = 0
StatistikEditAktiv% = 0
OrgPk% = -1
    
lstMerkzettel.Clear
ReDim MerkzettelBookmarks(0)
If (Merkzettel%) Then
    Call HoleArtikelAusMerkzettel
End If

Call DefErrPop
End Sub

Function StammdatenSpeichern%()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("StammdatenSpeichern%")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
Select Case DefErrAnswer(Err.Source, Err.Number, Err.Description, DefErrModul)
Case vbRetry
  Resume
Case vbIgnore
  Resume Next
End Select
End
DefErrEnd:
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Dim i%, j%, k%, l%, ind%, iBevorratungsZeit%, AngebotePruefen%, KuNr%, iProfilNr%, iLief%
Dim phTyp%, phBreite%, ok%, pkInd%, OrgPoslag%, BenutzerNr%, SsatzNeu%, iVal%
Dim LetztLiefDat%, iLlDat%, LetztLM%, iLLM%, AlphaReplace%
Dim lKuNr&, lRecno&, FabsRecno2&, FabsRecno3&
Dim dVal#, iFakturenRabatt#, dFap#
Dim h$, h2$, h3$, sKurz$, NewVersNr$, NewAlpha$, NewMatch$, NewEan$, aMatch$, sDebug$
Dim phText$, phVorschlag$, mKey$, AktAsatz$, AktSsatz$
Dim MatchArt As clsMatchArtikel
Dim MatchHilfsTaxe As clsMatchHilfsTaxe

StammdatenSpeichern% = 0
If (CheckControls% = 0) Then
    Call DefErrPop: Exit Function
End If

Set MatchArt = New clsMatchArtikel
Call MatchArt.InitMatch

sDebug$ = ""
Call WinArtDebug(sDebug$)
sDebug$ = "Speichern von " + StammdatenPzn$
Call WinArtDebug(sDebug$)

AlphaReplace% = 0

If (Asatz& > 0) Then
'    ast.GetRecord (Asatz& + 1)
'    Call Ast2String(AktAsatz$)
'    If AltAsatz$ > "" And AltAsatz$ <> AktAsatz$ Then
'        sDebug$ = "Die Artikelstammdaten wurden inzwischen verändert." + vbCr + "Ihre Änderungen werden nicht gespeichert!"
'        Call MsgBox(sDebug$, vbOKOnly Or vbInformation)
'        Call DefErrPop: Exit Function
'    End If
    
    With ast
        .pzn = lblHeaderWert(0).Caption
        .kurz = Left$(Trim(txtHeader(1).text) + Space$(50), Len(.kurz))
        .meng = Right$(Space$(50) + Trim(txtHeader(2).text), Len(.meng))
        .meh = Left$(Trim(txtHeader(3).text) + Space$(50), Len(.meh))
'        .meh = Right$(Space$(50) + Trim(txtHeader(3).text), Len(.meh))
        sKurz$ = ast.kurz + ast.meng + ast.meh
        If (para.Land = "D") Then
            sKurz$ = sKurz$ + vbTab + Right$(Space$(10) + Trim(txtStammdaten(15).text), Len(ast.Vnr))
        End If
    End With
    NewAlpha$ = MatchArt.MakeMatchCode(sKurz$, 2)
    h2$ = Mid$(NewAlpha$, 11, 3)
    Call CharToOem(NewAlpha$, NewAlpha$)
    If (para.Land = "D") Then
        Mid$(NewAlpha$, 11, 3) = h2$
    End If
        
    If (para.Land = "A") Then
        h2$ = Left$(ast.kurz, 10)
        NewMatch$ = MatchArt.MakeMatchCode(h2$, 1)
        Call CharToOem(NewMatch$, NewMatch$)
        ast.Vnr = Left$(Trim(txtStammdaten(8).text) + Space$(50), Len(ast.Vnr))
        NewMatch$ = Left$(NewMatch$ + Space$(6), 6) + MatchArt.MakeVnum(ast.Vnr)
    End If
    
    FabsErrf% = ast.IndexSearch(0, StammdatenPzn$, FabsRecno&)
    sDebug$ = "ast.IndexSearch(0): " + Format(FabsErrf%, "0") + "   " + Format(FabsRecno&, "0")
    Call WinArtDebug(sDebug$)

    If (FabsErrf% = 0) Then
        ast.GetRecord (FabsRecno& + 1)
        
        Call Ast2String(AktAsatz$)
        If AltAsatz$ > "" And AltAsatz$ <> AktAsatz$ Then
            sDebug$ = "Die Artikelstammdaten wurden inzwischen verändert." + vbCr + "Ihre Änderungen werden nicht gespeichert!"
            Call MsgBox(sDebug$, vbOKOnly Or vbInformation)
            Call DefErrPop: Exit Function
        End If
        
        sKurz$ = ast.kurz + ast.meng + ast.meh
        If (para.Land = "D") Then
            sKurz$ = sKurz$ + vbTab + ast.Vnr
        End If
        OrgAlpha$ = MatchArt.MakeMatchCode(sKurz$, 2)
        h2$ = Mid$(OrgAlpha$, 11, 3)
        Call CharToOem(OrgAlpha$, OrgAlpha$)
        If (para.Land = "D") Then
            Mid$(OrgAlpha$, 11, 3) = h2$
        End If
        
'        If (Tsatz& = 0) Then
        If (txtHeader(1).Visible) Or (para.Land = "D") Then
            If (OrgAlpha$ <> NewAlpha$) Then
                FabsErrf% = ast.IndexReplace(1, FabsRecno&, OrgAlpha$, NewAlpha$, FabsRecno&)
                sDebug$ = "ast.IndexReplace(1) " + Format(FabsErrf%, "0") + "   " + Format(FabsRecno&, "0") + "  " + OrgAlpha$ + "   " + NewAlpha$
                Call WinArtDebug(sDebug$)
                AlphaReplace% = True
            End If
        
            If (FabsErrf% = 0) Then
                If (para.Land = "A") Then
                    h2$ = Left$(ast.kurz, 10)
                    OrgMatch$ = MatchArt.MakeMatchCode(h2$, 1)
                    Call CharToOem(OrgMatch$, OrgMatch$)
                    OrgMatch$ = Left$(OrgMatch$ + Space$(6), 6) + MatchArt.MakeVnum(ast.Vnr)
                    
                    If (OrgMatch$ <> NewMatch$) Then
                        FabsErrf% = ast.IndexReplace(2, FabsRecno&, OrgMatch$, NewMatch$, FabsRecno&)
                        sDebug$ = "ast.IndexReplace(2) " + Format(FabsErrf%, "0") + "   " + Format(FabsRecno&, "0") + "  " + OrgMatch$ + "   " + NewMatch$
                        Call WinArtDebug(sDebug$)
                    End If
                End If
            End If
        End If
    Else
        FabsErrf% = ast.IndexInsert(0, StammdatenPzn$, FabsRecno&)
        sDebug$ = "ast.IndexInsert(0) " + Format(FabsErrf%, "0") + "   " + Format(FabsRecno&, "0") + "   " + StammdatenPzn$
        Call WinArtDebug(sDebug$)
        If (FabsErrf% = 0) Then
            FabsErrf% = ast.IndexInsert(1, NewAlpha$, FabsRecno2&)
            sDebug$ = "ast.IndexInsert(1) " + Format(FabsErrf%, "0") + "   " + Format(FabsRecno2&, "0") + "   " + NewAlpha$
            Call WinArtDebug(sDebug$)
        End If
        If (FabsErrf% = 0) Then
            If (para.Land = "A") Then
                FabsErrf% = ast.IndexInsert(2, NewMatch$, FabsRecno3&)
                sDebug$ = "ast.IndexInsert(2) " + Format(FabsErrf%, "0") + "   " + Format(FabsRecno3&, "0") + "   " + NewMatch$
                Call WinArtDebug(sDebug$)
            Else
                FabsRecno3& = FabsRecno2&
            End If
        End If
        If (FabsErrf% = 0) Then
            If (FabsRecno& <> FabsRecno2&) Or (FabsRecno& <> FabsRecno3&) Then
                FabsErrf% = 8
            End If
        End If
    End If
    
    If (FabsErrf% <> 0) Then
        sDebug$ = "Speichern nicht durchführbar! Bitte Artikeldaten reorganisieren!"
        Call MsgBox(sDebug$, vbOKOnly Or vbCritical)
        Call WinArtDebug(sDebug$)
        Call DefErrPop: Exit Function
    End If
        
'    If (Tsatz& = 0) Then
    If (txtHeader(1).Visible) Or (AlphaReplace%) Then
        With ast
            .kurz = Left$(Trim(txtHeader(1).text) + Space$(50), Len(.kurz))
            '.meng = Left$(Trim(txtHeader(2).text) + Space$(50), Len(.meng))
            .meng = Right$(Space$(50) + Trim(txtHeader(2).text), Len(.meng))
            .meh = Left$(Trim(txtHeader(3).text) + Space$(50), Len(.meh))
'            .meh = Right$(Space$(50) + Trim(txtHeader(3).text), Len(.meh))
        End With
    End If
    Asatz& = FabsRecno&
    
    ast.vc = txtStammdaten(0).text
    ast.gc = txtStammdaten(1).text
    ast.herst = txtStammdaten(2).text
    ast.lic = txtStammdaten(3).text
    ast.rez = txtStammdaten(4).text
    ast.kas = txtStammdaten(5).text
    ast.kasz = txtStammdaten(6).text
    ast.abl = txtStammdaten(7).text
    If (para.Land = "A") Then
        ast.Vnr = Trim(txtStammdaten(8).text) + Space$(10)
    Else
        ast.Vnr = Right$(Space$(10) + Trim(txtStammdaten(15).text), Len(ast.Vnr))
    End If
    ast.Lac = txtStammdaten(9).text
    ast.wg = txtStammdaten(10).text
    
    If (para.Land = "A") Then
        ast.ArtGruppe = xVal(txtStammdaten(13).text)
    End If
    
    ast.Aep = xVal(txtStammdaten2(3).text)
    ast.avp = xVal(txtStammdaten2(4).text)
    ast.kp = xVal(txtStammdaten2(5).text)
    ast.ka = xVal(txtStammdaten2(13).text)
            
    ast.kz = txtStammdaten5(0).text
    
    ast.mw = Format(cboStammdaten2(0).ListIndex, "0")
    
    If (para.Land = "A") And (Left$(txtStammdaten(10).text, 1) = "3") Then
        ast.meng2 = Right$(Space$(Len(ast.meng2)) + Trim(txtStammdaten(11).text), Len(ast.meng2))
        ast.pzn2 = txtStammdaten(12).text
    End If
    
    ast.PutRecord (Asatz& + 1)
    
    sDebug$ = "ast.PutRecord: " + Format(Asatz&, "0")
    Call WinArtDebug(sDebug$)
    
    ast.GetFirstRecord
    If (Asatz& > ast.ErstMax) Then
        ast.ErstMax = Asatz&
        ast.PutRecord (1)
        sDebug$ = "ast.erstmax: " + Format(ast.ErstMax, "0")
        Call WinArtDebug(sDebug$)
    End If

End If
    

SsatzNeu% = 0
If (Ssatz& > 0) Then
    OrgPoslag% = 0
    
'    ass.GetRecord (Ssatz& + 1)
'    Call Ass2String(AktSsatz$)
'    If AltSsatz$ > "" And AltSsatz$ <> AktSsatz$ Then
'        sDebug$ = "Die Artikelstatistik wurde inzwischen verändert." + vbCr + "Ihre Änderungen werden nicht gespeichert!"
'        Call MsgBox(sDebug$, vbOKOnly Or vbInformation)
'        Call DefErrPop: Exit Function
'    End If
    
    NewEan$ = CheckEan$(txtStammdaten3(0).text)
        
    FabsErrf% = ass.IndexSearch(0, StammdatenPzn$, FabsRecno&)
    sDebug$ = "ass.IndexSearch(0): " + Format(FabsErrf%, "0") + "   " + Format(FabsRecno&, "0")
    Call WinArtDebug(sDebug$)
    If (FabsErrf% = 0) Then
        ass.GetRecord (FabsRecno& + 1)
        
        Call Ass2String(AktSsatz$)
        If AltSsatz$ > "" And AltSsatz$ <> AktSsatz$ Then
            sDebug$ = "Die Artikelstatistik wurde inzwischen verändert." + vbCr + "Ihre Änderungen werden nicht gespeichert!"
            Call MsgBox(sDebug$, vbOKOnly Or vbInformation)
            Call DefErrPop: Exit Function
        End If
    
        OrgEan$ = CheckEan$(ass.ean)
        If (OrgEan$ <> NewEan$) Then
            FabsErrf% = ass.IndexReplace(1, FabsRecno&, OrgEan$, NewEan$, FabsRecno&)
            sDebug$ = "ass.IndexReplace(1) " + Format(FabsErrf%, "0") + "   " + Format(FabsRecno&, "0") + "  " + OrgEan$ + "   " + NewEan$
            Call WinArtDebug(sDebug$)
        End If
        
        OrgPoslag% = ass.poslag
    Else
        FabsErrf% = ass.IndexInsert(0, StammdatenPzn$, FabsRecno&)
        sDebug$ = "ass.IndexInsert(0) " + Format(FabsErrf%, "0") + "   " + Format(FabsRecno&, "0") + "   " + StammdatenPzn$
        Call WinArtDebug(sDebug$)
        If (FabsErrf% = 0) Then
            FabsErrf% = ass.IndexInsert(1, NewEan$, FabsRecno2&)
            sDebug$ = "ass.IndexInsert(1) " + Format(FabsErrf%, "0") + "   " + Format(FabsRecno2&, "0") + "   " + NewEan$
            Call WinArtDebug(sDebug$)
        End If
        If (FabsErrf% = 0) Then
            If (FabsRecno& <> FabsRecno2&) Then
                FabsErrf% = 8
            End If
        End If
    
        For i% = 0 To 3
            ass.quart(i%) = 0
        Next i%
        
        SsatzNeu% = True
    End If
    
    If (FabsErrf% <> 0) Then
        Call MsgBox("Speichern nicht durchführbar! Bitte Statistikdaten reorganisieren!", vbOKOnly Or vbCritical)
        Call DefErrPop: Exit Function
    End If
    
    Ssatz& = FabsRecno&
    
    
    h$ = Left$(cboStammdaten3(0).text, 1)
    If (h$ = "") Then
        h$ = " "
    End If
    txtStammdaten3(2).text = h$
    
    
    iLief% = 0
    h$ = cboStammdaten3(1).text
    ind% = InStr(h$, "(")
    If (ind% > 0) Then
        h$ = Mid$(h$, ind% + 1)
        h$ = Left$(h$, Len(h$) - 1)
        iLief% = Val(h$)
    End If
    h$ = Format(iLief%, "0")
    txtStammdaten3(12).text = h$
    
    
    
    ass.pzn = lblHeaderWert(0).Caption
    ass.ean = NewEan$
        
    pkInd% = 0
    h$ = cboStammdaten2(1).text
    ind% = InStr(h$, "(")
    If (ind% > 0) Then
        h$ = Mid$(h$, ind% + 1)
        h$ = Left$(h$, Len(h$) - 1)
        pkInd% = Val(h$)
    End If
    ass.pk = pkInd%
    
        
    ass.halt = UCase(txtStammdaten3(1).text)
    ass.pp = txtStammdaten3(2).text
    
    ass.abl1 = iDate(txtStammdaten3(3).text)
    ass.abl2 = iDate(txtStammdaten3(4).text)
    
    h$ = Trim(txtStammdaten3(5).text)
    If (h$ = "") And (SsatzNeu%) Then
        h$ = Format(Now, "DDMMYY")
    End If
    ass.anlage = iDate(h$)
        
    ass.bm = xVal(txtStammdaten3(7).text)
    ass.mm = xVal(txtStammdaten3(8).text)
    ass.vbm = xVal(txtStammdaten3(9).text)
    ass.vmm = xVal(txtStammdaten3(10).text)
    ass.opt = xVal(txtStammdaten3(11).text)
    ass.Lief = xVal(txtStammdaten3(12).text)
    ass.poslag = xVal(txtStammdaten3(13).text)
        
    With flxStammdaten4(2)
        LetztLiefDat% = 0
        LetztLM% = 0
        For i% = 0 To 4
            j% = 4 - i%
            
            iLlDat% = iDate(.TextMatrix(i% + 1, 0))
            ass.lldat(j%) = iLlDat%
            
            iLief% = 0
            h$ = .TextMatrix(i% + 1, 1)
            ind% = InStr(h$, "(")
            If (ind% > 0) Then
                h$ = Mid$(h$, ind% + 1)
                h$ = Left$(h$, Len(h$) - 1)
                iLief% = Val(h$)
            End If
            ass.llief(j%) = iLief%
            
            ass.llrm(j%) = xVal(.TextMatrix(i% + 1, 2))
            ass.llnm(j%) = xVal(.TextMatrix(i% + 1, 3))
            iLLM% = ass.llrm(j%) + ass.llnm(j%)
            If (iLLM% > 0) Then
                If (iLlDat% > LetztLiefDat%) Then
                    LetztLiefDat% = iLlDat%
                    LetztLM% = iLLM%
                End If
            End If
        Next i%
        If (LetztLiefDat% > 0) Then
            ass.lld = LetztLiefDat%
            ass.llm = LetztLM%
        End If
    End With
    
    With flxStammdaten6(0)
        ass.tplatz = xVal(.TextMatrix(1, 1))
        For i% = 0 To 3
'            ass.Max(i%) = xVal(.TextMatrix(1, i% + 2))
            iVal% = xVal(.TextMatrix(1, i% + 2))
            If (iVal% < 0) Then
                iVal% = iVal% + 256
            End If
            ass.Max(i%) = iVal%
        Next i%
        
        ass.tlager = xVal(.TextMatrix(2, 1))
        For i% = 0 To 3
'            ass.akt(i%) = xVal(.TextMatrix(2, i% + 2))
            iVal% = xVal(.TextMatrix(2, i% + 2))
            If (iVal% < 0) Then
                iVal% = iVal% + 256
            End If
            ass.akt(i%) = iVal%
        Next i%
        
        ass.tmm = xVal(.TextMatrix(3, 1))
        For i% = 0 To 3
'            ass.min(i%) = xVal(.TextMatrix(3, i% + 2))
            iVal% = xVal(.TextMatrix(3, i% + 2))
            If (iVal% < 0) Then
                iVal% = iVal% + 256
            End If
            ass.min(i%) = iVal%
        Next i%
    End With
    
    With flxStammdaten6(1)
        ass.fplatz = xVal(.TextMatrix(1, 1))
        ass.flager = xVal(.TextMatrix(2, 1))
        ass.fmm = xVal(.TextMatrix(3, 1))
    End With
    
    
    With flxStammdaten4(0)
        For i% = 1 To (.Rows - 1)
            j% = 9 - i% + 1
            ass.vkdat(j%) = iDate(.TextMatrix(i%, 0))
            ass.vkmng(j%) = xVal(.TextMatrix(i%, 1))
        Next i%
    End With
    With flxStammdaten4(1)
        For i% = 1 To (.Rows - 1)
            j% = 17 - i% + 1
            ass.vkmon(j%) = iDate(.TextMatrix(i%, 0))
            ass.vkmmng(j%) = xVal(.TextMatrix(i%, 1))
        Next i%
    End With
'    With flxStammdaten4(2)
'        For i% = 1 To (.Rows - 1)
'            ass.quart(i% - 1) = xVal(.TextMatrix(i%, 1))
'        Next i%
'    End With
    
    ass.Lac2 = txtStammdaten(14).text
    ass.RowaUeberLagerKz = txtStammdaten3(16).text
        
    ass.PutRecord (Ssatz& + 1)

    sDebug$ = "ass.PutRecord: " + Format(Ssatz&, "0")
    Call WinArtDebug(sDebug$)
    
    ass.GetFirstRecord
    If (Ssatz& > ass.ErstMax) Then
        ass.ErstMax = Ssatz&
        ass.PutRecord (1)
        sDebug$ = "ass.erstmax: " + Format(ass.ErstMax, "0")
        Call WinArtDebug(sDebug$)
    End If
    
    If (ass.poslag <> OrgPoslag%) Then
        BenutzerNr% = 1
        If (SignaturBeiPoslag%) Then
            BenutzerNr% = HoleBenutzerSignatur
        End If
        If (BenutzerNr% > 0) Then
            Call SpeicherLagerBewegung(StammdatenPzn$, OrgPoslag%, ass.poslag, BenutzerNr%)
        Else
            ass.poslag = OrgPoslag%
            ass.PutRecord (Ssatz& + 1)
        
            sDebug$ = "ass.PutRecord: " + Format(Ssatz&, "0")
            Call WinArtDebug(sDebug$)
    
            Call MsgBox("Ohne gültiges Passwort KEINE Lagerstandsänderung zulässig!" + vbCrLf + "Vorgang abgebrochen", vbExclamation)
        End If
    End If
End If
    

If (KunBezugDbOk) Then
    Set KunBezugDB = OpenDatabase("KunBezug.mdb", False, False)
    Set PhCareRec = KunBezugDB.OpenRecordset("PharmCareMask", dbOpenTable)
    PhCareRec.index = "Unique"

    SQLStr$ = "DELETE * FROM PharmCareMask WHERE PZN = " + StammdatenPzn$
    KunBezugDB.Execute (SQLStr$)
End If

j% = 1
With flxStammdaten5(0)
    For i% = 1 To (.Rows - 1)
        ok% = 0
        phText$ = Trim(.TextMatrix(i%, 0))
        If (phText$ <> "") Then
            If (Asc(phText$) > 32) Then
                ok% = True
            End If
        End If
        If (ok%) Then
            ok% = 0
            h$ = Trim(.TextMatrix(i%, 1))
            ind% = InStr(h$, "(")
            If (ind% > 0) Then
                h$ = Mid$(h$, ind% + 1)
                h$ = Left$(h$, Len(h$) - 1)
                phTyp% = Val(h$)
                ok% = True
            End If
        End If
        If (ok%) Then
            ok% = 0
            ind% = Val(Trim(.TextMatrix(i%, 2)))
            If (ind% > 0) And (ind% <= 30) Then
                phBreite% = ind%
                ok% = True
            End If
        End If
        If (ok%) Then
            phVorschlag$ = Trim(.TextMatrix(i%, 3))
            
            If (KunBezugDbOk) Then
                PhCareRec.AddNew
                PhCareRec!pzn = Val(StammdatenPzn)
                PhCareRec!LaufNr = j%
                PhCareRec!Bezeichnung = phText$
                PhCareRec!Breite = phBreite%
                PhCareRec!Typ = phTyp%
                PhCareRec!Default = phVorschlag
                PhCareRec.Update
            Else
                With PhCareMask
                    .pzn = StammdatenPzn$
                    .LaufNr = Format(j%, "00")
                    .text = phText$
                    .ErfTyp = phTyp%
                    .Breite = phBreite%
                    .ErfDef = phVorschlag$
                End With
            
                mKey$ = StammdatenPzn$ + Format(j%, "00")
                FabsErrf% = PhCareMask.IndexSearch(0, mKey$, FabsRecno&)
                If (FabsErrf% <> 0) Then
                    FabsErrf% = PhCareMask.IndexInsert(0, mKey$, FabsRecno&)
                End If
                If (FabsErrf% = 0) Then
                    PhCareMask.PutRecord (FabsRecno&)
                Else
                    Call DefErrPop: Exit Function
                End If
            End If
            
            j% = j% + 1
        End If
    Next i%
End With

If (KunBezugDbOk) Then
    KunBezugDB.Close
Else
    For i% = j% To 20
        mKey$ = StammdatenPzn$ + Format(i%, "00")
        FabsErrf% = PhCareMask.IndexSearch(0, mKey$, FabsRecno&)
        If (FabsErrf% = 0) Then
            lRecno& = FabsRecno&
            FabsErrf% = PhCareMask.IndexDelete(0, FabsRecno&, mKey$, FabsRecno&)
        Else
            Exit For
        End If
        If (FabsErrf% = 0) Then
            PhCareMask.DeleteRecord (lRecno&)
        Else
            Call DefErrPop: Exit Function
        End If
    Next i%
End If
    
If (Nsatz& > 0) Then
    With flxStammdaten2(0)
        For i% = 0 To 4
            j% = i% ' 4 - i%
            nnek.BelegDat(j%) = iDate(.TextMatrix(i% + 1, 0))
            nnek.Beleg(j%) = .TextMatrix(i% + 1, 1)
            
            iLief% = 0
            h$ = .TextMatrix(i% + 1, 2)
            ind% = InStr(h$, "(")
            If (ind% > 0) Then
                h$ = Mid$(h$, ind% + 1)
                h$ = Left$(h$, Len(h$) - 1)
                iLief% = Val(h$)
            End If
            nnek.LiefNr(j%) = iLief%
            
            nnek.lm(j%) = xVal(.TextMatrix(i% + 1, 3))
            nnek.rm(j%) = xVal(.TextMatrix(i% + 1, 4))
            
'            nnek.art(j%) = xVal(.TextMatrix(i% + 1, 5))
            nnek.art(j%) = Val(Left$(.TextMatrix(i% + 1, 5), 2))
            
            nnek.NNAEP(j%) = xVal(.TextMatrix(i% + 1, 6))
        Next i%
    End With
    
    nnek.PutRecord (Nsatz& + 1)
End If
    
If (Hsatz& > 0) Then
    If (Trim(StammdatenPzn$) = "") Then
        StammdatenPzn$ = Trim(txtHeader(0).text)
    End If
    If (Trim(StammdatenPzn$) = "") Then
        StammdatenPzn$ = Space$(7)
    End If
    With hTaxe
        .pzn = StammdatenPzn$
        .kurz = Left$(Trim(txtHeader(1).text) + Space$(50), Len(.kurz))
        .meng = Left$(Trim(txtHeader(2).text) + Space$(50), Len(.meng))
        .meh = Left$(Trim(txtHeader(3).text) + Space$(50), Len(.meh))
        sKurz$ = .kurz '+ ast.meng + ast.meh
    End With
        
    Set MatchHilfsTaxe = New clsMatchHilfsTaxe
    Call MatchHilfsTaxe.InitMatch
    NewAlpha$ = MatchHilfsTaxe.MakeMatchCode(sKurz$, 2)
    Call CharToOem(NewAlpha$, NewAlpha$)
    
    If (Trim(hTaxe.pzn) = "") Then
        If (NeuerLief%) Then
            FabsErrf% = 1
        Else
            FabsErrf% = 0
            FabsRecno = Hsatz&
        End If
    Else
        FabsErrf% = hTaxe.IndexSearch(0, hTaxe.pzn, FabsRecno&)
        sDebug$ = "hTaxe.IndexSearch(0): " + Format(FabsErrf%, "0") + "   " + Format(FabsRecno&, "0")
        Call WinArtDebug(sDebug$)
    End If
    
    If (FabsErrf% = 0) Then
'        If (Tsatz& = 0) Then
            hTaxe.GetRecord (FabsRecno& + 1)
            sKurz$ = hTaxe.kurz '+ ast.meng + ast.meh
            OrgAlpha$ = MatchHilfsTaxe.MakeMatchCode(sKurz$, 2)
            Call CharToOem(OrgAlpha$, OrgAlpha$)
    
            If (OrgAlpha$ <> NewAlpha$) Then
                FabsErrf% = hTaxe.IndexReplace(1, FabsRecno&, OrgAlpha$, NewAlpha$, FabsRecno&)
                sDebug$ = "hTaxe.IndexReplace(1) " + Format(FabsErrf%, "0") + "   " + Format(FabsRecno&, "0") + "  " + OrgAlpha$ + "   " + NewAlpha$
                Call WinArtDebug(sDebug$)
            End If
'        End If
    Else
        FabsErrf% = hTaxe.IndexInsert(0, StammdatenPzn$, FabsRecno&)
        sDebug$ = "hTaxe.IndexInsert(0) " + Format(FabsErrf%, "0") + "   " + Format(FabsRecno&, "0") + "   " + StammdatenPzn$
        Call WinArtDebug(sDebug$)
        If (FabsErrf% = 0) Then
            FabsErrf% = hTaxe.IndexInsert(1, NewAlpha$, FabsRecno2&)
            sDebug$ = "hTaxe.IndexInsert(1) " + Format(FabsErrf%, "0") + "   " + Format(FabsRecno2&, "0") + "   " + NewAlpha$
            Call WinArtDebug(sDebug$)
        End If
        If (FabsErrf% = 0) Then
            If (FabsRecno& <> FabsRecno2&) Then
                FabsErrf% = 8
            End If
        End If
    End If
    
    If (FabsErrf% <> 0) Then
        Call MsgBox("Speichern nicht durchführbar! Bitte Hilfstaxe reorganisieren!", vbOKOnly Or vbCritical)
        Call DefErrPop: Exit Function
    End If
    
'    If (Tsatz& = 0) Then
        With hTaxe
            .pzn = StammdatenPzn$
            .kurz = Left$(Trim(txtHeader(1).text) + Space$(50), Len(.kurz))
            .meng = Left$(Trim(txtHeader(2).text) + Space$(50), Len(.meng))
            .meh = Left$(Trim(txtHeader(3).text) + Space$(50), Len(.meh))
        End With
'    End If
    Hsatz& = FabsRecno&
    
    With hTaxe
        .Aep = xVal(txtStammdaten7(0).text)
        .avp = xVal(txtStammdaten7(1).text)
        .kp = xVal(txtStammdaten7(2).text)
        .Gstufe = Right$(Space$(Len(.Gstufe)) + Format(xVal(txtStammdaten7(4).text), "0.000"), Len(.Gstufe))
        .MinAns = txtStammdaten7(5).text
        .mw = Format(cboStammdaten7(0).ListIndex, "0")
    
        .vc = txtStammdaten7(7).text
        .vDatum = txtStammdaten7(8).text
        .rez = txtStammdaten7(9).text
        .kas = txtStammdaten7(10).text
        .wg = txtStammdaten7(11).text
    
        .ArzneiBuch = txtStammdaten7(12).text
        .LichtSchutz = txtStammdaten7(13).text
        .SepVen = txtStammdaten7(14).text
        .cave = txtStammdaten7(15).text
        .aufbew = txtStammdaten7(16).text
        .sucht = txtStammdaten7(17).text
        .vet = txtStammdaten7(18).text
        .gal = txtStammdaten7(19).text
        .Status = txtStammdaten7(20).text
        .lager1 = txtStammdaten7(21).text
        .lager2 = txtStammdaten7(22).text
        .alkohol = txtStammdaten7(23).text
        .Abgrenz = txtStammdaten7(24).text
        .Gruppe = txtStammdaten7(25).text
        
        .PutRecord (Hsatz& + 1)
        
        sDebug$ = "hTaxe.PutRecord: " + Format(Hsatz&, "0")
        Call WinArtDebug(sDebug$)
    
        
        .GetFirstRecord
        If (Hsatz& > .ErstMax) Then
            .ErstMax = Hsatz&
            .PutRecord (1)
            sDebug$ = "hTaxe.erstmax: " + Format(.ErstMax, "0")
            Call WinArtDebug(sDebug$)
        End If
    End With
End If

If (para.Land = "A") Then
    dFap# = xVal(txtStammdaten2(9).text)
    If (dFap# <> OrgFap#) Then
        If (dFap# > 0) Then
            SQLStr$ = "SELECT * FROM FAP WHERE Pzn='" + StammdatenPzn$ + "'"
            Set FapRec = FapDB.OpenRecordset(SQLStr$)
            If (FapRec.RecordCount > 0) Then
                FapRec.Edit
            Else
                FapRec.AddNew
            End If
            FapRec!pzn = StammdatenPzn$
            FapRec!fap = dFap#
            FapRec.Update
        Else
            SQLStr$ = "DELETE * FROM FAP WHERE Pzn='" + StammdatenPzn$ + "'"
            FapDB.Execute (SQLStr$)
        End If
    End If
End If

If (lstMerkzettel.ListCount > 0) Then
    Call LoescheArtikelAusMerkzettel
    Call MachEtiketten
End If

StammdatenSpeichern% = True

Call DefErrPop
End Function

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

If (StammdatenStart$ = "") Then StammdatenStart$ = "0006"   ' "0103"
Call TabDisable
ind% = Val(Left$(StammdatenStart$, 2))
TxtInd% = Val(Mid$(StammdatenStart$, 3))
tabStammdaten.Tab = ind%
Call TabEnable(ind%)
TxtInd% = 0

Call DefErrPop
End Sub

Private Sub txtHeader_GotFocus(index As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("txtHeader_GotFocus")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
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
'If (tabOptionen.Tab <> 3) Then
'    cmdOk.SetFocus
'End If

With txtHeader(index)
    .SelStart = 0
    .SelLength = Len(.text)
End With


iEditModus% = EDIT_ALLES
If (index = 0) Then
    iEditModus% = EDIT_GANZ
End If

Call DefErrPop
End Sub

Private Sub txtHeader_LostFocus(index As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("txtHeader_LostFocus")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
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


Private Sub txtStammdaten_GotFocus(index As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("txtStammdaten_GotFocus")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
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
Dim CodeText$
'If (tabOptionen.Tab <> 3) Then
'    cmdOk.SetFocus
'End If

With flxStammdaten(0)
    .Redraw = False
    For i% = 0 To (.Rows - 1)
        .row = i%
        .col = 0
        .CellFontBold = (Val(.TextMatrix(i%, 1)) = index)
    Next i%
    .Redraw = True
End With

picQuittieren.Visible = False
flxQuittieren.Visible = False
CodeText$ = ""
If (index = 8) Then
    CodeText$ = HoleNormZeilen
ElseIf (index = 9) Then
    CodeText$ = HoleLagerCodeZeilen
ElseIf (index = 10) Then
    If (para.Land = "D") Then
        CodeText$ = HoleWarengruppenZeilen
    End If
ElseIf (index = 11) Then
    If (para.Land = "D") Then
        CodeText$ = HoleCodeZeilen("AT", txtStammdaten(index).text)
    End If
ElseIf (index = 12) Then
    If (para.Land = "D") Then
        CodeText$ = HoleCodeZeilen("IS", txtStammdaten(index).text)
    End If
ElseIf (index = 13) Then
    If (para.Land = "D") Then
        If (txtStammdaten(index).text <> "") Then
            CodeText$ = HoleIndikBereicheZeilen
        End If
    Else
        CodeText$ = Artikelgruppe$(-1)
    End If
End If
If (CodeText$ <> "") Then
    Call AnzeigeKommentar(CodeText$, index)
End If


With txtStammdaten(index)
    .SelStart = 0
    .SelLength = Len(.text)
End With

iEditModus% = EDIT_ALLES
If (index = 1) Or (index = 10) Then
    iEditModus% = EDIT_GANZ
ElseIf (para.Land = "A") Then
    If (index = 11) Then
        iEditModus% = EDIT_KOMMA
'    ElseIf (index = 12) Then
'        iEditModus% = EDIT_GANZ
    End If
End If

Call DefErrPop
End Sub

Private Sub txtStammdaten_LostFocus(index As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("txtStammdaten_LostFocus")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
Select Case DefErrAnswer(Err.Source, Err.Number, Err.Description, DefErrModul)
Case vbRetry
  Resume
Case vbIgnore
  Resume Next
End Select
End
DefErrEnd:
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!

If (ActiveControl.Name <> flxQuittieren.Name) Then
    picQuittieren.Visible = False
    flxQuittieren.Visible = False
End If

If (iEditModus% = EDIT_DATUM) Then
    Call CheckTextDatum(txtStammdaten(index), 0)
'ElseIf (iEditModus% = 3) Then
'    Call CheckTextVNR(txtStammdaten(Index), 0)
ElseIf (iEditModus% = 5) Then
    Call CheckTextAltDatum(txtStammdaten(index), 0)
End If
                
Call DefErrPop
End Sub

Private Sub txtStammdaten_Change(index As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("txtStammdaten_Change")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
Select Case DefErrAnswer(Err.Source, Err.Number, Err.Description, DefErrModul)
Case vbRetry
  Resume
Case vbIgnore
  Resume Next
End Select
End
DefErrEnd:
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!

With txtStammdaten(index)
    If (.Visible) And (.Enabled) Then
        If (index = 9) And (Asatz& > 0) Then
            txtStammdaten3(6).text = .text
        ElseIf (index = 10) And (Asatz& > 0) Then
            txtStammdaten3(14).text = .text
        ElseIf (index = 14) And (Ssatz& > 0) Then
            txtStammdaten3(15).text = .text
        End If
    End If
End With

Call DefErrPop
End Sub

Private Sub txtStammdaten2_GotFocus(index As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("txtStammdaten2_GotFocus")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
Select Case DefErrAnswer(Err.Source, Err.Number, Err.Description, DefErrModul)
Case vbRetry
  Resume
Case vbIgnore
  Resume Next
End Select
End
DefErrEnd:
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!

If (index = 3) Then
    OrgAep# = xVal(txtStammdaten2(index).text)
End If

With txtStammdaten2(index)
    .SelStart = 0
    .SelLength = Len(.text)
End With

iEditModus% = EDIT_GANZ
If (index = 3) Or (index = 4) Or (index = 5) Or (index = 9) Then
    iEditModus% = EDIT_KOMMA
End If

Call DefErrPop
End Sub

Private Sub txtStammdaten2_LostFocus(index As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("txtStammdaten2_LostFocus")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
Select Case DefErrAnswer(Err.Source, Err.Number, Err.Description, DefErrModul)
Case vbRetry
  Resume
Case vbIgnore
  Resume Next
End Select
End
DefErrEnd:
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!

If (iEditModus% = EDIT_DATUM) Then
    Call CheckTextDatum(txtStammdaten2(index), 2)
End If

If (index = 3) Then
    If (xVal(txtStammdaten2(index).text) <> OrgAep#) Then
        If (txtStammdaten2(4).Enabled) Then
            If (MsgBox("AVP neu kalkulieren?", vbQuestion Or vbYesNo Or vbDefaultButton1) = vbYes) Then
                Call AvpKalkTabelle(cboStammdaten2(1).text)
            End If
        End If
    End If
End If

Call DefErrPop
End Sub

Private Sub txtStammdaten3_GotFocus(index As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("txtStammdaten3_GotFocus")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
Select Case DefErrAnswer(Err.Source, Err.Number, Err.Description, DefErrModul)
Case vbRetry
  Resume
Case vbIgnore
  Resume Next
End Select
End
DefErrEnd:
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Dim CodeText$

'If (tabOptionen.Tab <> 3) Then
'    cmdOk.SetFocus
'End If

picQuittieren.Visible = False
flxQuittieren.Visible = False
CodeText$ = ""
If (index = 6) Then
    CodeText$ = HoleLagerCodeZeilen
ElseIf (index = 14) Then
    If (para.Land = "D") Then
        CodeText$ = HoleWarengruppenZeilen
    End If
End If
If (CodeText$ <> "") Then
    Call AnzeigeKommentar(CodeText$, 300 + index)
End If


With txtStammdaten3(index)
    .SelStart = 0
    .SelLength = Len(.text)
End With

iEditModus% = EDIT_GANZ
If (index = 1) Then
    iEditModus% = EDIT_ALLES
ElseIf (index >= 3) And (index <= 5) Then
    iEditModus% = EDIT_DATUM
ElseIf (index = 11) Then
    iEditModus% = EDIT_KOMMA
ElseIf (index = 13) Then
    iEditModus% = EDIT_GANZ_NEGATIV
ElseIf (index = 6) Or (index = 15) Or (index = 16) Then
    iEditModus% = EDIT_ALLES
End If

Call DefErrPop
End Sub
    
Private Sub txtStammdaten3_LostFocus(index As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("txtStammdaten3_LostFocus")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
Select Case DefErrAnswer(Err.Source, Err.Number, Err.Description, DefErrModul)
Case vbRetry
  Resume
Case vbIgnore
  Resume Next
End Select
End
DefErrEnd:
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!

If (iEditModus% = EDIT_DATUM) Then
    Call CheckTextDatum(txtStammdaten3(index), 2)
End If

Call DefErrPop
End Sub

Private Sub txtStammdaten3_Change(index As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("txtStammdaten3_Change")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
Select Case DefErrAnswer(Err.Source, Err.Number, Err.Description, DefErrModul)
Case vbRetry
  Resume
Case vbIgnore
  Resume Next
End Select
End
DefErrEnd:
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!

With txtStammdaten3(index)
    If (.Visible) And (.Enabled) Then
        If (index = 6) Then
            txtStammdaten(9).text = .text
        ElseIf (index = 14) Then
            txtStammdaten(10).text = .text
        ElseIf (index = 15) Then
            txtStammdaten(14).text = .text
        End If
    End If
End With

Call DefErrPop
End Sub

Private Sub txtStammdaten5_GotFocus(index As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("txtStammdaten5_GotFocus")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
Select Case DefErrAnswer(Err.Source, Err.Number, Err.Description, DefErrModul)
Case vbRetry
  Resume
Case vbIgnore
  Resume Next
End Select
End
DefErrEnd:
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
'If (tabOptionen.Tab <> 3) Then
'    cmdOk.SetFocus
'End If

With txtStammdaten5(index)
    .SelStart = 0
    .SelLength = Len(.text)
End With

iEditModus% = EDIT_ALLES

Call DefErrPop
End Sub

Private Sub txtStammdaten5_LostFocus(index As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("txtStammdaten5_LostFocus")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
Select Case DefErrAnswer(Err.Source, Err.Number, Err.Description, DefErrModul)
Case vbRetry
  Resume
Case vbIgnore
  Resume Next
End Select
End
DefErrEnd:
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!

If (iEditModus% = EDIT_DATUM) Then
    Call CheckTextDatum(txtStammdaten5(index), 2)
End If

Call DefErrPop
End Sub

Private Sub txtStammdaten7_GotFocus(index As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("txtStammdaten7_GotFocus")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
Select Case DefErrAnswer(Err.Source, Err.Number, Err.Description, DefErrModul)
Case vbRetry
  Resume
Case vbIgnore
  Resume Next
End Select
End
DefErrEnd:
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!

With txtStammdaten7(index)
    .SelStart = 0
    .SelLength = Len(.text)
End With

iEditModus% = EDIT_ALLES
If (index < 7) And (index <> 5) Then
    iEditModus% = EDIT_KOMMA
ElseIf (index = 8) Or (index = 11) Then
    iEditModus% = EDIT_GANZ
End If

Call DefErrPop
End Sub

Private Sub txtStammdaten7_LostFocus(index As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("txtStammdaten7_LostFocus")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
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

If (iEditModus% = EDIT_DATUM) Then
    Call CheckTextDatum(txtStammdaten7(index), 2)
End If

If (index = 5) Then
    h$ = Trim(txtStammdaten7(index))
    If (h$ <> "") Then
        With lblStammdatenZusatz7(0)
            .Width = fmeSenkrecht(6).Left - .Left
            .Caption = "( " + Format(GetMindestAnsatz(h$), "0") + " Cent)"
            .Visible = True
        End With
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

If (TypeOf ActiveControl Is TextBox) Then
    If (ActiveControl.Name <> txtAuswahl(0).Name) Then
        EditAktiv% = True
    End If
    
    If (iEditModus% <> EDIT_ALLES) Then
        If (Chr$(KeyAscii) = ",") Then KeyAscii = Asc(".")
        If (KeyAscii >= 32) And ((KeyAscii < 48) Or (KeyAscii > 57)) And ((iEditModus% <> EDIT_KOMMA) Or (Chr$(KeyAscii) <> ".")) And ((iEditModus% <> EDIT_GANZ_NEGATIV) Or (Chr$(KeyAscii) <> "-")) Then
            Beep
            KeyAscii = 0
        End If
    End If
End If

'If (TypeOf ActiveControl Is TextBox) Then
'    If (ActiveControl.Name <> txtAusnahmenHerst(0).Name) Then
'        If (Chr$(KeyAscii) = ",") Then KeyAscii = Asc(".")
''        If (KeyAscii >= 32) And ((KeyAscii < 48) Or (KeyAscii > 57)) And ((EditModus% <> 4) Or (Chr$(KeyAscii) <> ".")) Then
'        If (KeyAscii >= 32) And ((KeyAscii < 48) Or (KeyAscii > 57)) And ((ActiveControl.Name <> txtAusnahmenZW.Name) Or (Chr$(KeyAscii) <> ".")) Then
'            Beep
'            KeyAscii = 0
'        End If
'    End If
'End If

'If (ActiveControl.Name = txtStammdaten(0).Name) Then
'    If (KeyAscii >= 32) And ((KeyAscii < 48) Or (KeyAscii > 57)) Then
'        Beep
'        KeyAscii = 0
'    End If
'End If

Call DefErrPop
End Sub

Sub TabDisable()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("TabDisable")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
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

For i% = 0 To 6
    fmeStammdaten(i%).Visible = False
Next i%

Call DefErrPop
End Sub

Sub TabEnable(hTab%)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("TabEnable")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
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

fmeStammdaten(hTab%).Visible = True

If (KundenBlattModus% > 0) Then
'    If (htab% = 0) Then
'        If (KundenBlattModus% = 1) Then
'            chkKundenBlatt(0).SetFocus
'        Else
'            chkKundenBlatt(1).SetFocus
'        End If
'    ElseIf (htab% = 1) Then
'        chkKundenBlatt2(0).SetFocus
'    ElseIf (htab% = 2) Then
'        chkKundenBlatt3(0).SetFocus
'    End If
Else
    If (hTab% = 0) Then
        If (Me.Visible) Then
            If (NeuerLief%) Then
                txtHeader(1).SetFocus
            Else
                txtStammdaten(TxtInd%).SetFocus
            End If
        End If
    ElseIf (hTab% = 1) Then
        If (Me.Visible) Then
            For i% = 0 To 13
                With txtStammdaten2(i%)
                    If (.Visible) And (.Enabled) Then
                        .SetFocus
                        Exit For
                    End If
                End With
            Next i%
        End If
    ElseIf (hTab% = 2) Then
        If (Me.Visible) Then txtStammdaten3(0).SetFocus
    ElseIf (hTab% = 3) Then
        If (Me.Visible) Then flxStammdaten4(0).SetFocus
    ElseIf (hTab% = 4) Then
        If (Me.Visible) Then txtStammdaten5(0).SetFocus
    ElseIf (hTab% = 5) Then
        If (Me.Visible) Then flxStammdaten6(0).SetFocus
    ElseIf (hTab% = 6) Then
        If (Me.Visible) Then
            If (NeuerLief%) Then
                txtHeader(0).SetFocus
            Else
                txtStammdaten7(0).SetFocus
            End If
        End If
    End If
    If (Me.Visible) And (NeuerLief%) Then
        txtHeader(1).SetFocus
    End If
End If

Call DefErrPop
End Sub

Private Sub txtAuswahl_GotFocus(index As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("txtAuswahl_GotFocus")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
Select Case DefErrAnswer(Err.Source, Err.Number, Err.Description, DefErrModul)
Case vbRetry
  Resume
Case vbIgnore
  Resume Next
End Select
End
DefErrEnd:
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!

With txtAuswahl(index)
    .SelStart = 0
    .SelLength = Len(.text)
End With
iEditModus% = EDIT_ALLES

Call DefErrPop
End Sub

Private Sub InitTextControls()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("InitTextControls")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
Select Case DefErrAnswer(Err.Source, Err.Number, Err.Description, DefErrModul)
Case vbRetry
  Resume
Case vbIgnore
  Resume Next
End Select
End
DefErrEnd:
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Dim i%, j%
Dim c As Object


txtStammdaten(0).text = String(1, "X")
txtStammdaten(1).text = String(2, "9")
txtStammdaten(2).text = String(5, "X")
txtStammdaten(3).text = String(1, "X")
txtStammdaten(4).text = String(2, "X")
txtStammdaten(5).text = String(3, "X")
txtStammdaten(6).text = String(2, "X")
txtStammdaten(7).text = String(1, "X")
txtStammdaten(8).text = String(4, "9")
txtStammdaten(9).text = String(1, "X")
txtStammdaten(10).text = String(2, "9")
txtStammdaten(14).text = String(1, "X")
txtStammdaten(15).text = String(8, "X")


For i% = 0 To 10
    txtStammdaten2(i%).text = String(10, "9")
Next i%
For i% = 10 To 13
    txtStammdaten2(i%).text = String(1, "9")
Next i%
If (para.Land = "D") Then
    txtStammdaten2(11).text = String(10, "9")
End If
txtStammdaten2(14).text = String(2, "9")


txtStammdaten3(0).text = String(13, "9")
txtStammdaten3(1).text = String(1, "X")
txtStammdaten3(2).text = String(1, "X")
txtStammdaten3(6).text = String(1, "X")
For i% = 3 To 11
    txtStammdaten3(i%).text = String(6, "9")
Next i%
txtStammdaten3(12).text = String(4, "9")
txtStammdaten3(13).text = String(6, "9")
txtStammdaten3(14).text = String(2, "9")
txtStammdaten3(15).text = String(1, "X")
txtStammdaten3(16).text = String(1, "X")

txtStammdaten7(0).text = String(10, "9")
txtStammdaten7(1).text = String(10, "9")
txtStammdaten7(2).text = String(10, "9")
txtStammdaten7(3).text = String(1, "X")
txtStammdaten7(4).text = String(10, "9")
txtStammdaten7(5).text = String(1, "9")
txtStammdaten7(6).text = String(2, "X")
txtStammdaten7(7).text = String(1, "X")
txtStammdaten7(8).text = String(4, "9")
txtStammdaten7(9).text = String(2, "X")
txtStammdaten7(10).text = String(3, "X")
txtStammdaten7(11).text = String(1, "9")
txtStammdaten7(12).text = String(2, "X")
txtStammdaten7(13).text = String(1, "X")
txtStammdaten7(14).text = String(1, "X")
txtStammdaten7(15).text = String(1, "X")
txtStammdaten7(16).text = String(2, "X")
txtStammdaten7(17).text = String(1, "X")
txtStammdaten7(18).text = String(1, "X")
txtStammdaten7(19).text = String(1, "X")
txtStammdaten7(20).text = String(1, "X")
txtStammdaten7(21).text = String(1, "X")
txtStammdaten7(22).text = String(1, "X")
txtStammdaten7(23).text = String(1, "X")
txtStammdaten7(24).text = String(2, "X")
txtStammdaten7(25).text = String(1, "X")
    

If (para.Land = "A") Then
    txtStammdaten(8).text = String(10, "9")
    txtStammdaten(11).text = String(8, "9")
    txtStammdaten(12).text = String(7, "9")
'    txtStammdaten2(15).text = String(11, "9")
End If


For i% = 0 To 15
    txtStammdaten(i%).MaxLength = Len(txtStammdaten(i%).text)
Next i%
For i% = 0 To 14
    txtStammdaten2(i%).MaxLength = Len(txtStammdaten2(i%).text)
Next i%
For i% = 0 To 16
    txtStammdaten3(i%).MaxLength = Len(txtStammdaten3(i%).text)
Next i%
For i% = 0 To 25
    txtStammdaten7(i%).MaxLength = Len(txtStammdaten7(i%).text)
Next i%

For i% = 0 To (AnzLblAuswahl% - 1)
    txtAuswahl(i%).text = String(20, "X")
    txtAuswahl(i%).MaxLength = Len(txtAuswahl(i%).text)
Next i%

txtHeader(0).text = String(7, "X")
txtHeader(1).text = String(28, "X")
txtHeader(2).text = String(5, "X")
txtHeader(3).text = String(2, "X")
For i% = 0 To 3
    txtHeader(i%).MaxLength = Len(txtHeader(i%).text)
Next i%

On Error Resume Next
For Each c In Controls
    If (TypeOf c Is TextBox) Then
        c.Width = TextWidth(c.text) + 90
        c.text = ""
'        If (c.Name = txtStammdaten(0).Name) Then
'            c.BorderStyle = 0
'            c.BackColor = fmeStammdaten(0).BackColor
'        End If
    End If
Next
On Error GoTo DefErr

txtHeader(0).Width = TextWidth(String(9, "X")) + 90
txtHeader(1).Width = TextWidth(String(32, "X")) + 90
txtHeader(2).Width = TextWidth(String(7, "X")) + 90
txtHeader(3).Width = TextWidth(String(3, "X")) + 90

Call DefErrPop
End Sub

Sub EnableAuswahl()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("EnableAuswahl")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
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
Dim c As Control
    
StammdatenPzn$ = ""

cmdToolbar(4).Enabled = False
mnuBearbeitenInd(MENU_F5).Enabled = cmdToolbar(4).Enabled

cmdToolbar(5).Enabled = True
mnuBearbeitenInd(MENU_F6).Enabled = cmdToolbar(5).Enabled

cmdToolbar(7).Enabled = False
mnuBearbeitenInd(MENU_F8).Enabled = cmdToolbar(7).Enabled

cmdToolbar(MENU_SF2).Enabled = False
mnuBearbeitenInd(MENU_SF2).Enabled = cmdToolbar(MENU_SF2).Enabled
cmdToolbar(MENU_SF3).Enabled = False
mnuBearbeitenInd(MENU_SF3).Enabled = cmdToolbar(MENU_SF3).Enabled
    
For i% = MENU_SF5 To MENU_SF8
    If (i% <> MENU_SF6) Then
        cmdToolbar(i%).Enabled = False
        mnuBearbeitenInd(i%).Enabled = cmdToolbar(i%).Enabled
    End If
Next i%

mnuBearbeitenZusatzInd(0).Enabled = False
mnuLagerstand.Enabled = False
mnuAVP.Enabled = False
mnuArtikelInfo.Enabled = False

'For i% = 0 To 0
'    mnuDruckenInd(i%).Enabled = False
'Next i%
mnuReorg.Enabled = True


For i% = 0 To 6
    If (tabStammdaten.TabEnabled(i%)) Then
        tabStammdaten.Tab = i%
        Exit For
    End If
Next i%
tabStammdaten.Enabled = False

On Error Resume Next
For Each c In Controls
    If (TypeOf c Is TextBox) Then
        c.text = ""
    ElseIf (TypeOf c Is CheckBox) Or (TypeOf c Is OptionButton) Then
        c.Value = 0
    ElseIf (TypeOf c Is MSFlexGrid) Then
        c.Rows = c.FixedRows
    End If
Next
On Error GoTo DefErr

Call InfoMain.ZeigeInfoBereich("", False)

For i% = 0 To (AnzLblHeader% - 1)
    lblHeader(i%).Visible = False
    lblHeaderWert(i%).Visible = False
Next i%

For i% = 0 To (AnzLblAuswahl% - 1)
    lblAuswahl(i%).Visible = True
    txtAuswahl(i%).Visible = True
Next i%

Call ZeigeAnzahl

For i% = 0 To 3
    txtHeader(i%).Visible = 0
Next i%

If (para.Land = "A") Then
    For i% = 11 To 12
        lblStammdaten(i%).Visible = False
        txtStammdaten(i%).Visible = False
    Next i%
End If
        
lblStammdaten(14).Visible = (para.Land = "D")
txtStammdaten(15).Visible = (para.Land = "D")

txtAuswahl(0).SetFocus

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

For i% = 0 To (AnzLblAnzahl% - 1)
    lblAnzahl(i%).Visible = True
    lblAnzahlWert(i%).Visible = True
Next i%
If (StammdatenModus% = 0) Then
    
    lblAnzahl(0).Caption = "Artikelstamm"
    
    FabsErrf% = ast.IndexCountRecords(0, FabsRecno&)
    lAnz& = FabsRecno&
    FabsErrf% = ast.IndexCountDeleted(0, FabsRecno&)
    lAnz& = lAnz& - FabsRecno&
    lblAnzahlWert(0).Caption = Format(lAnz&, "0")
    
    FabsErrf% = ass.IndexCountRecords(0, FabsRecno&)
    lAnz& = FabsRecno&
    FabsErrf% = ass.IndexCountDeleted(0, FabsRecno&)
    lAnz& = lAnz& - FabsRecno&
    lblAnzahlWert(1).Caption = Format(lAnz&, "0")
Else
    lblAnzahl(1).Visible = False
    lblAnzahlWert(1).Visible = False
    
    lblAnzahl(0).Caption = "Hilfstaxe"
    
    FabsErrf% = hTaxe.IndexCountRecords(0, FabsRecno&)
    lAnz& = FabsRecno&
    FabsErrf% = hTaxe.IndexCountDeleted(0, FabsRecno&)
    lAnz& = lAnz& - FabsRecno&
    lblAnzahlWert(0).Caption = Format(lAnz&, "0")
End If

Call DefErrPop
End Sub

Sub DisableAuswahl(Optional NeuePreise% = 0)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("DisableAuswahl")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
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
Dim dPreis#
Dim ch$, h$
    
With tabStammdaten
    For i% = 0 To (.Tabs - 1)
        .TabVisible(i%) = True
    Next i%
End With

If (StammdatenModus% = 0) Then
    cmdToolbar(4).Enabled = Not (NeuerLief%) And (Asatz& > 0)
Else
    cmdToolbar(4).Enabled = Not (NeuerLief%) And (Hsatz& > 0)
End If
mnuBearbeitenInd(MENU_F5).Enabled = cmdToolbar(4).Enabled

cmdToolbar(5).Enabled = Not (NeuerLief%)
mnuBearbeitenInd(MENU_F6).Enabled = cmdToolbar(5).Enabled

cmdToolbar(7).Enabled = True
mnuBearbeitenInd(MENU_F8).Enabled = cmdToolbar(7).Enabled

cmdToolbar(MENU_SF2).Enabled = True
mnuBearbeitenInd(MENU_SF2).Enabled = cmdToolbar(MENU_SF2).Enabled
cmdToolbar(MENU_SF3).Enabled = True
mnuBearbeitenInd(MENU_SF3).Enabled = cmdToolbar(MENU_SF3).Enabled
cmdToolbar(MENU_SF4).Enabled = Not (NeuerLief%)
mnuBearbeitenInd(MENU_SF4).Enabled = cmdToolbar(MENU_SF4).Enabled
cmdToolbar(MENU_SF5).Enabled = Not (NeuerLief%)
mnuBearbeitenInd(MENU_SF5).Enabled = cmdToolbar(MENU_SF5).Enabled
cmdToolbar(MENU_SF7).Enabled = (HatProduktInfo%(TaxeRec) <> 0)
mnuBearbeitenInd(MENU_SF7).Enabled = cmdToolbar(MENU_SF7).Enabled

mnuBearbeitenZusatzInd(0).Enabled = (Asatz& > 0) And (Ssatz& > 0)
mnuLagerstand.Enabled = (Ssatz& > 0)
mnuAVP.Enabled = (Asatz& > 0)
mnuArtikelInfo.Enabled = (Asatz& > 0)


'For i% = 3 To 9
'    mnuDruckenInd(i%).Enabled = False
'Next i%
mnuReorg.Enabled = False

With tabStammdaten
    .Enabled = True
    .TabEnabled(2) = (Ssatz& > 0)
    .TabEnabled(3) = (Ssatz& > 0)
    .TabEnabled(4) = (Asatz& > 0)
    .TabEnabled(5) = (Asatz& > 0)
    .TabEnabled(6) = (Hsatz& > 0)
    If (StammdatenModus% = 0) Then
        .Tab = 1
        .Tab = StartKarteiReiter%
    Else
        .Tab = 6
    End If
End With

For i% = 0 To (AnzLblHeader% - 1)
    lblHeader(i%).Visible = True
    lblHeaderWert(i%).Visible = True
Next i%

For i% = 0 To (AnzLblAuswahl% - 1)
    lblAuswahl(i%).Visible = False
    txtAuswahl(i%).Visible = False
Next i%

For i% = 0 To 14
    txtStammdaten(i%).Locked = (Tsatz& <> 0)
Next i%
If (para.Land = "A") And (Asatz& > 0) Then
    txtStammdaten(7).Locked = 0
End If
txtStammdaten(15).Locked = (Asatz& = 0)
If (Asatz& > 0) Or (NeuerLief%) Then
    txtStammdaten(10).Locked = False
    If (para.Land = "D") Then
        If (Tsatz& > 0) Then
            If (TaxeRec!Lagerung <> 1) And (TaxeRec!Lagerung <> 4) Then
                txtStammdaten(9).Locked = False
                txtStammdaten(14).Locked = False
            End If
        End If
    Else
        txtStammdaten(9).Locked = False
        txtStammdaten(13).Locked = False
        txtStammdaten(14).Locked = False
    End If
End If

If (Ssatz& > 0) Then
    txtStammdaten(14).Locked = False
    With txtStammdaten3(6)
        .text = txtStammdaten(9).text
        .Locked = txtStammdaten(9).Locked
        If (.Locked) Then
            .BackColor = lblStammdaten(0).BackColor
        Else
            .BackColor = vbWhite
        End If
    End With
    With txtStammdaten3(14)
        .text = txtStammdaten(10).text
        .Locked = txtStammdaten(10).Locked
        If (.Locked) Then
            .BackColor = lblStammdaten(0).BackColor
        Else
            .BackColor = vbWhite
        End If
    End With
    With txtStammdaten3(15)
        .text = txtStammdaten(14).text
        .Locked = txtStammdaten(14).Locked
        If (.Locked) Then
            .BackColor = lblStammdaten(0).BackColor
        Else
            .BackColor = vbWhite
        End If
    End With
End If

For i% = 0 To 15
    With txtStammdaten(i%)
        If (.Locked) Then
            .BackColor = lblStammdaten(0).BackColor
        Else
            .BackColor = vbWhite
        End If
    End With
Next i%

If (Ueberschriften%) Then
    lblSection(1).Visible = (Tsatz& > 0)
End If
flxStammdaten(0).Visible = (Tsatz& > 0)
If (para.Land = "D") Then
    For i% = 11 To 13
        lblStammdaten(i%).Visible = (Tsatz& > 0)
        txtStammdaten(i%).Visible = (Tsatz& > 0)
    Next i%
End If

lblStammdaten2(4).Visible = (Asatz& > 0) Or (NeuerLief%)
For i% = 3 To 5
    txtStammdaten2(i%).Visible = (Asatz& > 0) Or (NeuerLief%)
Next i%
If (Ueberschriften%) Then
    lblSection2(1).Visible = (Asatz& > 0) Or (NeuerLief%)
End If


With txtStammdaten2(12)
    .Enabled = Not (Tsatz& <> 0)
    If Not (.Enabled) Then
        .BackColor = lblStammdaten(0).BackColor
    Else
        .BackColor = vbWhite
    End If
    cboStammdaten2(0).Enabled = .Enabled
    cboStammdaten2(0).BackColor = .BackColor
End With


For i% = 13 To 14
    lblStammdaten2(i%).Visible = (Asatz& > 0) Or (NeuerLief%)
    txtStammdaten2(i%).Visible = (Asatz& > 0) Or (NeuerLief%)
Next i%
cboStammdaten2(1).Visible = (Asatz& > 0) Or (NeuerLief%)
txtStammdaten2(14).Visible = 0

With txtStammdaten2(4)
    .Enabled = IstKalkulierbar%(StammdatenPzn$)
    If Not (.Enabled) Then
        .BackColor = lblStammdaten(0).BackColor
    Else
        .BackColor = vbWhite
    End If
    
    cboStammdaten2(1).Enabled = .Enabled
    cboStammdaten2(1).BackColor = .BackColor
    
    If (para.Land = "A") Then
        txtStammdaten2(13).Enabled = .Enabled
        txtStammdaten2(13).BackColor = .BackColor
        
        txtStammdaten2(14).Enabled = .Enabled
        txtStammdaten2(14).BackColor = .BackColor
        
        If (.Enabled = False) Then
            txtStammdaten2(13).text = ""
            txtStammdaten2(14).text = "0"
            cboStammdaten2(1).ListIndex = 0
        End If
    End If
End With

If (Ueberschriften%) Then
    lblSection2(2).Visible = (Nsatz& > 0)
End If
flxStammdaten2(0).Visible = (Nsatz& > 0)

If (NeuePreise%) And (Tsatz > 0) Then
    dPreis# = xVal(txtStammdaten2(3).text)
    If (dPreis# = 0) Then
        For i% = 3 To 5
            txtStammdaten2(i%).text = txtStammdaten2(i% - 3).text
        Next i%
        EditAktiv% = True
    End If
        
    If (Ssatz& > 0) And (para.Land = "D") Then
        If (Trim(txtStammdaten3(0).text) = "") Then
            If (Trim(TaxeRec!ean) <> "") Then
                txtStammdaten3(0).text = TaxeRec!ean
            End If
        End If
    End If
End If

If (para.Land = "A") Then
    ch$ = Left$(txtStammdaten(10).text, 1)
    If (Ueberschriften%) Then
        With lblSection(1)
            .Visible = (Tsatz& > 0) Or (ch$ = "3")
            If (ch$ = "3") Then
                .Caption = "Bestell-Größen"
            Else
                .Caption = "Artikel-Info"
            End If
        End With
    End If
    For i% = 2 To 6
'        lblStammdaten(i%).Visible = (ch$ <> "3")
        txtStammdaten(i%).Visible = (ch$ <> "3")
    Next i%
    For i% = 11 To 12
        lblStammdaten(i%).Visible = (ch$ = "3")
        txtStammdaten(i%).Visible = (ch$ = "3")
        txtStammdaten(i%).Width = txtStammdaten(5).Width
    Next i%
    
    If (ch$ = "3") Then
        For i% = 4 To 5
            With txtStammdaten(i%)
                .Visible = True
                .Locked = True
                .BackColor = lblStammdaten(0).BackColor
            End With
        Next i%
        txtStammdaten(4).text = hTaxe.rez
        txtStammdaten(5).text = hTaxe.kas
    End If
    
    For i% = 6 To 6
        lblStammdaten2(i%).Visible = False
        txtStammdaten2(i%).Visible = False
    Next i%
    For i% = 10 To 11
        lblStammdaten2(i%).Visible = False
        txtStammdaten2(i%).Visible = False
    Next i%
    For i% = 0 To 1
        chkStammdaten2(i%).Visible = False
    Next i%
    For i% = 0 To 2
        lblStammdatenZusatz2(i%).Visible = False
    Next i%
    
    With txtStammdaten2(9)
        .Enabled = (Ssatz& > 0)
        If Not (.Enabled) Then
            .BackColor = lblStammdaten(0).BackColor
        Else
            .BackColor = vbWhite
        End If
    End With
End If

With tabStammdaten
    For i% = 0 To (.Tabs - 1)
        .TabVisible(i%) = .TabEnabled(i%)
    Next i%
End With

Call DefErrPop
End Sub

Private Function CheckControls%()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("CheckControls%")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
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
Dim h$

ret% = True
    
If (ret%) Then
    If (txtHeader(0).Visible) Then
        h$ = Trim(txtHeader(0).text)
        If (h$ <> "") Then
            h$ = MakePzn(h$)
            If (h$ = "") Then
                ret% = 0
                txtHeader(0).SetFocus
            Else
                txtHeader(0).text = h$
            End If
        End If
    End If
End If

'If (ret%) Then
'    If (Trim(txtStammdaten(0).text) = "") Then
'        tabStammdaten.Tab = 0
'        txtStammdaten(0).SetFocus
'        ret% = 0
'    End If
'End If
'If (ret%) Then
'    If (Trim(txtStammdaten(1).text) = "") Then
'        tabStammdaten.Tab = 0
'        txtStammdaten(1).SetFocus
'        ret% = 0
'    End If
'End If
'
'If (ret% = 0) Then
'    Call MsgBox("Bitte zuerst die Dateneingabe vervollständigen !", vbCritical Or vbOKOnly)
'End If
'
'If (ret%) Then
'    ret% = CheckTextAltDatum(txtStammdaten(6), 0)
'End If
'If (ret%) Then
'    ret% = CheckTextDatum(txtStammdaten(13), 0)
'End If
'If (ret%) Then
'    ret% = CheckTextDatum(txtStammdaten3(3), 2)
'End If
'If (ret%) Then
'    ret% = CheckTextVNR(txtStammdaten(12), 0)
'End If


CheckControls% = ret%

Call DefErrPop
End Function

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

OrgStammdatenPzn$ = StammdatenPzn$
Call EnableAuswahl
If (StammdatenListe$ <> "") Then
    SendKeys "%DDA", True
ElseIf (AufrufMitLief%) Then
    StammdatenPzn$ = OrgStammdatenPzn$
    
    txtAuswahl(0).text = StammdatenPzn$
    cmdOk(0).Value = True
End If

Call DefErrPop
End Sub

Private Function CheckÄnderung%()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("CheckÄnderung%")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
Select Case DefErrAnswer(Err.Source, Err.Number, Err.Description, DefErrModul)
Case vbRetry
  Resume
Case vbIgnore
  Resume Next
End Select
End
DefErrEnd:
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Dim ret%, MsgErg%

ret% = True
    
If (EditAktiv%) Then
    If (OrgPk% >= 0) And (OrgPk% <> cboStammdaten2(1).ListIndex) Then
        If (MsgBox("AVP neu kalkulieren?", vbQuestion Or vbYesNo Or vbDefaultButton1) = vbYes) Then
            Call AvpKalkTabelle(cboStammdaten2(1).text)
        End If
        OrgPk% = cboStammdaten2(1).ListIndex
    End If
    
    MsgErg% = MsgBox("Änderungen speichern ?", vbYesNo Or vbDefaultButton2)
    If (MsgErg% = vbYes) Then
        If (StatistikEditAktiv%) Then
            MsgErg% = MsgBox("Achtung: Damit werden auch die geänderten Statistikdaten gespeichert!" + vbCrLf + "Speicherung durchführen?", vbYesNo Or vbDefaultButton2)
        End If
    End If
    If (MsgErg% = vbYes) Then
        If (StammdatenSpeichern% = 0) Then
            ret% = 0
        End If
    End If
End If

EditAktiv% = (ret% = 0)
If (EditAktiv% = 0) Then
    StatistikEditAktiv% = EditAktiv%
End If
    
CheckÄnderung% = ret%

Call DefErrPop
End Function

Sub EndeDll()
End
End Sub

Sub ArtikelLöschen(LöschPzn$, Optional LöschModus% = 15)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("ArtikelLöschen")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
Select Case DefErrAnswer(Err.Source, Err.Number, Err.Description, DefErrModul)
Case vbRetry
  Resume
Case vbIgnore
  Resume Next
End Select
End
DefErrEnd:
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Dim i%, lm%, ldat%
Dim NewMatch$, NewEan$, sKurz$, hPzn$, sDebug$, txt$, h2$
Dim MatchArt As clsMatchArtikel
Dim MatchHilfsTaxe As clsMatchHilfsTaxe

If (LöschModus% = 15) Then
    If (MsgBox("Aktuellen Artikel löschen ?", vbYesNo Or vbDefaultButton2 Or vbQuestion) <> vbYes) Then
        Call DefErrPop: Exit Sub
    End If
End If

sDebug$ = ""
Call WinArtDebug(sDebug$)
sDebug$ = "Löschen von " + LöschPzn$
Call WinArtDebug(sDebug$)

txt$ = Space$(36)
FabsErrf% = ast.IndexSearch(0, LöschPzn$, FabsRecno&)
sDebug$ = "ast.IndexSearch(0): " + Format(FabsErrf%, "0") + "   " + Format(FabsRecno&, "0")
Call WinArtDebug(sDebug$)
If (FabsErrf% = 0) Then
    ast.GetRecord (FabsRecno& + 1)
    txt$ = ast.kurz + ast.meng + " " + ast.meh
End If
                

If (StammdatenModus% = 0) Then
    If (LöschModus% And 1) Then
        Set MatchArt = New clsMatchArtikel
        Call MatchArt.InitMatch
        
        FabsErrf% = ast.IndexSearch(0, LöschPzn$, FabsRecno&)
        sDebug$ = "ast.IndexSearch(0): " + Format(FabsErrf%, "0") + "   " + Format(FabsRecno&, "0")
        Call WinArtDebug(sDebug$)
        If (FabsErrf% = 0) Then
            Asatz& = FabsRecno&
            ast.GetRecord (FabsRecno& + 1)
            txt$ = ast.kurz + ast.meng + " " + ast.meh
                
            FabsErrf% = ast.IndexDelete(0, Asatz&, LöschPzn$, FabsRecno&)
            sDebug$ = "ast.IndexDelete(0): " + Format(FabsErrf%, "0") + "   " + Format(Asatz&, "0") + "   " + LöschPzn$
            Call WinArtDebug(sDebug$)
            If (FabsErrf% = 0) Then
                sKurz$ = ast.kurz + ast.meng + ast.meh
                If (para.Land = "D") Then
                    sKurz$ = sKurz$ + vbTab + ast.Vnr
                End If
                NewMatch$ = MatchArt.MakeMatchCode(sKurz$, 2)
                h2$ = Mid$(NewMatch, 11, 3)
                Call CharToOem(NewMatch$, NewMatch$)
                If (para.Land = "D") Then
                    Mid$(NewMatch$, 11, 3) = h2$
                End If
                
                FabsErrf% = ast.IndexDelete(1, Asatz&, NewMatch$, FabsRecno&)
                sDebug$ = "ast.IndexDelete(1): " + Format(FabsErrf%, "0") + "   " + Format(Asatz&, "0") + "   " + NewMatch$
                Call WinArtDebug(sDebug$)
            End If
            If (FabsErrf% = 0) Then
                If (para.Land = "A") Then
                    sKurz$ = Left$(ast.kurz, 10)
                    NewMatch$ = MatchArt.MakeMatchCode(sKurz$, 1)
                    Call CharToOem(NewMatch$, NewMatch$)
                    NewMatch$ = Left$(NewMatch$ + Space$(6), 6) + MatchArt.MakeVnum(ast.Vnr)
        
                    FabsErrf% = ast.IndexDelete(2, Asatz&, NewMatch$, FabsRecno&)
                    sDebug$ = "ast.IndexDelete(2): " + Format(FabsErrf%, "0") + "   " + Format(Asatz&, "0") + "   " + NewMatch$
                    Call WinArtDebug(sDebug$)
                End If
            End If
            
            If (FabsErrf% <> 0) Then
                sDebug$ = "Löschen nicht durchführbar! Bitte Artikeldaten reorganisieren!"
                Call MsgBox(sDebug$, vbOKOnly Or vbCritical)
                Call WinArtDebug(sDebug$)
                Call DefErrPop: Exit Sub
            End If
            
            Call ast.DeleteRecord(Asatz& + 1)
            
            sDebug$ = "ast.DeleteRecord: " + Format(Asatz&, "0")
            Call WinArtDebug(sDebug$)
        
    '        ast.GetFirstRecord
    '        If (Asatz& = ast.erstmax) Then
    '            ast.erstmax = Asatz& - 1
    '            ast.PutRecord (1)
    '            sDebug$ = "ast.erstmax: " + Format(ast.erstmax, "0")
    '            Call winartdebug(sDebug$)
    '        End If
        End If
    End If
            
    If (LöschModus% And 2) Then
        FabsErrf% = ass.IndexSearch(0, LöschPzn$, FabsRecno&)
        sDebug$ = "ass.IndexSearch(0): " + Format(FabsErrf%, "0") + "   " + Format(FabsRecno&, "0")
        Call WinArtDebug(sDebug$)
        If (FabsErrf% = 0) Then
            Ssatz& = FabsRecno&
            ass.GetRecord (FabsRecno& + 1)
            
            If (MsgBox("Lieferdaten in Merkzettel stellen?", vbQuestion Or vbYesNo Or vbDefaultButton1) = vbYes) Then
                For i% = 0 To 4
                    ldat% = ass.lldat(i%)
                    If (ldat% > 0) Then
                        lm% = ass.llrm(i%) + ass.llnm(i%)
                        If (lm% > 0) Then
                            Call InsertArtikelInMerkzettel(LöschPzn$, txt$, ldat%, ldat%, ass.llief(i%), lm%)
                        End If
                    End If
                Next i%
            End If
            
            FabsErrf% = ass.IndexDelete(0, Ssatz&, LöschPzn$, FabsRecno&)
            sDebug$ = "ass.IndexDelete(0): " + Format(FabsErrf%, "0") + "   " + Format(Ssatz&, "0") + "   " + LöschPzn$
            Call WinArtDebug(sDebug$)
            If (FabsErrf% = 0) Then
                NewEan$ = CheckEan$(ass.ean)
                FabsErrf% = ass.IndexDelete(1, Ssatz&, NewEan$, FabsRecno&)
                sDebug$ = "ast.IndexDelete(1): " + Format(FabsErrf%, "0") + "   " + Format(Ssatz&, "0") + "   " + NewEan$
                Call WinArtDebug(sDebug$)
            End If
                
            If (FabsErrf% <> 0) Then
                sDebug$ = "Löschen nicht durchführbar! Bitte Statistikdaten reorganisieren!"
                Call MsgBox(sDebug$, vbOKOnly Or vbCritical)
                Call WinArtDebug(sDebug$)
                Call DefErrPop: Exit Sub
            End If
            
            Call ass.DeleteRecord(Ssatz& + 1)
            
            sDebug$ = "ass.DeleteRecord: " + Format(Ssatz&, "0")
            Call WinArtDebug(sDebug$)
        
    '        ass.GetFirstRecord
    '        If (Ssatz& = ass.erstmax) Then
    '            ass.erstmax = Ssatz& - 1
    '            ass.PutRecord (1)
    '            sDebug$ = "ass.erstmax: " + Format(ass.erstmax, "0")
    '            Call winartdebug(sDebug$)
    '        End If
        End If
    End If
Else
    Set MatchHilfsTaxe = New clsMatchHilfsTaxe
    Call MatchHilfsTaxe.InitMatch
    
    hPzn$ = LöschPzn$
    If (Trim(hPzn$) = "") Then
        hPzn$ = Trim(txtHeader(0).text)
    End If
    If (Trim(hPzn$) = "") Then
        hPzn$ = Space$(7)
    End If
    
    If (Trim(hPzn$) = "") Then
        FabsErrf% = 0
        FabsRecno = Hsatz&
    Else
        FabsErrf% = hTaxe.IndexSearch(0, hPzn$, FabsRecno&)
        sDebug$ = "hTaxe.IndexSearch(0): " + Format(FabsErrf%, "0") + "   " + Format(FabsRecno&, "0")
        Call WinArtDebug(sDebug$)
    End If
    
    If (FabsErrf% = 0) Then
        Hsatz& = FabsRecno&
        hTaxe.GetRecord (FabsRecno& + 1)
            
        FabsErrf% = hTaxe.IndexDelete(0, Hsatz&, hPzn$, FabsRecno&)
        sDebug$ = "hTaxe.IndexDelete(0): " + Format(FabsErrf%, "0") + "   " + Format(Hsatz&, "0") + "   " + hPzn$
        Call WinArtDebug(sDebug$)
        If (FabsErrf% = 0) Then
            sKurz$ = hTaxe.kurz '+ ast.meng + ast.meh
            NewMatch$ = MatchHilfsTaxe.MakeMatchCode(sKurz$, 2)
            Call CharToOem(NewMatch$, NewMatch$)
            FabsErrf% = hTaxe.IndexDelete(1, Hsatz&, NewMatch$, FabsRecno&)
            sDebug$ = "hTaxe.IndexDelete(1): " + Format(FabsErrf%, "0") + "   " + Format(Hsatz&, "0") + "   " + NewMatch$
            Call WinArtDebug(sDebug$)
        End If
            
        If (FabsErrf% <> 0) Then
            sDebug$ = "Löschen nicht durchführbar! Bitte Hilfstaxe reorganisieren!"
            Call MsgBox(sDebug$, vbOKOnly Or vbCritical)
            Call WinArtDebug(sDebug$)
            Call DefErrPop: Exit Sub
        End If
        
        Call hTaxe.DeleteRecord(Hsatz& + 1)
        
        sDebug$ = "hTaxe.DeleteRecord: " + Format(Hsatz&, "0")
        Call WinArtDebug(sDebug$)
    
'        hTaxe.GetFirstRecord
'        If (Hsatz& = hTaxe.erstmax) Then
'            hTaxe.erstmax = Hsatz& - 1
'            hTaxe.PutRecord (1)
'            sDebug$ = "hTaxe.erstmax: " + Format(hTaxe.erstmax, "0")
'            Call winartdebug(sDebug$)
'        End If
    End If
End If
        
If (LöschModus% = 15) Then
    Call EnableAuswahl
End If

Call DefErrPop
End Sub

Sub InsertArtikelInMerkzettel(pzn$, text$, DAT%, dt%, Lief%, lm%)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("InsertArtikelInMerkzettel")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
Select Case DefErrAnswer(Err.Source, Err.Number, Err.Description, DefErrModul)
Case vbRetry
  Resume
Case vbIgnore
  Resume Next
End Select
End
DefErrEnd:
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Dim i%, STAMMLOS%, Version%
Dim MzMax&
Dim satz!, xrec!, xrec1!
Dim h$, feld$, match$, Cmnd$, ch$, SQLStr$

SQLStr$ = "SELECT * FROM TAXE WHERE PZN = " + pzn$
Set TaxeRec = TaxeDB.OpenRecordset(SQLStr$)
If (TaxeRec.EOF = False) Then text$ = UCase(text$)

Set MerkzettelRec = MerkzettelDB.OpenRecordset("Merkzettel", dbOpenTable)
MerkzettelRec.index = "Pzn"

MerkzettelRec.AddNew

MerkzettelRec!pzn = pzn$
MerkzettelRec!txt = text$
MerkzettelRec!BestellDatum = MakeDateStr$(DAT%)
MerkzettelRec!LieferDatum = MakeDateStr$(dt%)
MerkzettelRec!Lief = Lief%
MerkzettelRec!lm = lm%
MerkzettelRec!loesch = 0

MerkzettelRec.Update

'BESORGT.pzn = pzn$
'BESORGT.Flag = " "
'BESORGT.text = text$
'BESORGT.f1 = " "
'BESORGT.dat = dat%
'BESORGT.Leer = String$(4, 0)
'BESORGT.f2 = " "
'BESORGT.dt = dt%
'BESORGT.Leer1 = String$(4, 0)
'BESORGT.lief = lief%
'BESORGT.lm = lm%
'BESORGT.rest = Chr$(13) + Chr$(10)
'
'If (para.Land = "A") Then
'    BESORGT.SatzLock (1)
'    BESORGT.GetRecord (1)
'    MzMax& = FNSATZ&(BESORGT.erstmax)
'
'    MzMax& = MzMax& + 1
'    If (MzMax& > 65535) Then MzMax& = 65535
'    BESORGT.PutRecord (MzMax& + 1)
'
'    BESORGT.erstmax = fnint%(MzMax&)
'    BESORGT.erstdruck = "*"
'    BESORGT.PutRecord (1)
'    BESORGT.SatzUnLock (1)
'Else
'    match$ = Left$(BESORGT.text, 6) + BESORGT.pzn + MKDate(BESORGT.dat)
'
'    'CHR$(0) und \ ersetzen durch Space
'    For i% = 1 To Len(match$)
'        ch$ = Mid$(match$, i%, 1)
'        If (ch$ = Chr$(0)) Or (ch$ = "\") Then Mid$(match$, i%, 1) = " "
'    Next i%
'
'    FabsErrf% = BESORGT.IndexInsert(0, BESORGT.pzn, FabsRecno&)
'    xrec! = FabsRecno&
'
'    FabsErrf% = BESORGT.IndexInsert(1, match$, FabsRecno&)
'    xrec1! = FabsRecno&
'
'    If (xrec! <> xrec1!) Then
'        Call MsgBox("Unterschiedliche Records im Merkzettel!", vbOKOnly Or vbCritical, "FABSP")
'    End If
'
'    satz! = xrec!
'
'    BESORGT.PutRecord (satz! + 1)
'
'    BESORGT.SatzLock (1)
'    BESORGT.GetRecord (1)
'    'LockError! = 0
'    'MzMax& = FNSATZ%(CVI%(Left$(StammlosFix$, 2)))
'    MzMax& = FNSATZ&(BESORGT.erstmax)
'    If (xrec! > MzMax&) Then
'        MzMax& = xrec!
'        If (MzMax& > 65535) Then MzMax& = 65535
'        BESORGT.erstmax = fnint%(MzMax&)
'    '    StammlosFix$ = MKI$(fnint%(MzMax&)) + "*" + Mid$(StammlosFix$, 4)
'        BESORGT.PutRecord (1)
'    End If
'    BESORGT.SatzUnLock (1)
'End If

Call DefErrPop
End Sub

Sub HoleArtikelAusMerkzettel()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("HoleArtikelAusMerkzettel")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
Select Case DefErrAnswer(Err.Source, Err.Number, Err.Description, DefErrModul)
Case vbRetry
  Resume
Case vbIgnore
  Resume Next
End Select
End
DefErrEnd:
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Dim i%, j%, l%, ind%, iAnz%, iLm%, iSum%, iDt%, iLief%, iVal%(3), xAktiv%, iBound%, menge%
Dim AltRecno&
Dim satz!, dBm!
Dim h$, h2$, AltKey$, match$, ch$, ArtName$, ArtMenge$, ArtMeh$, bText$

Set MerkzettelRec = MerkzettelDB.OpenRecordset("Merkzettel", dbOpenTable)
MerkzettelRec.index = "Pzn"

MerkzettelRec.Seek "=", StammdatenPzn$
If (MerkzettelRec.NoMatch) Then
    Call DefErrPop: Exit Sub
End If

With lstMerkzettel
    .Clear
    Do
        If (MerkzettelRec!pzn <> StammdatenPzn$) Then
            Exit Do
        End If
        
        If (Trim(txtHeader(1).text) = "") Then
            bText$ = MerkzettelRec!txt
            If (StammdatenPzn$ = "9999999") Then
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
            txtHeader(1).text = ArtName$
            txtHeader(2).text = ArtMenge$
            txtHeader(3).text = ArtMeh$
        End If
        
        iLm% = MerkzettelRec!lm
        h2$ = Format(MerkzettelRec!LieferDatum, "DDMMYY")
        h$ = "1" + vbTab + Format(iDate(h2$), "00000")
        h$ = h$ + vbTab + Format(iLm%, "0") + vbTab + Format(MerkzettelRec!Lief, "0") + vbTab
        .AddItem h$
        
        iBound% = UBound(MerkzettelBookmarks()) + 1
        ReDim Preserve MerkzettelBookmarks(iBound%)
        MerkzettelBookmarks(iBound%) = MerkzettelRec.Bookmark
    
        MerkzettelRec.MoveNext
        If (MerkzettelRec.EOF) Then
            Exit Do
        End If
    Loop
    
    iSum% = 0
    iDt% = 0
    iLm% = 0
    iLief% = 0
    menge% = 0
    iAnz% = .ListCount
    For i% = 1 To .ListCount
        h$ = .List(i% - 1)
        For j% = 1 To 4
            ind% = InStr(h$, vbTab)
            iVal%(j% - 1) = Val(Left$(h$, ind% - 1))
            h$ = Mid$(h$, ind% + 1)
        Next j%
        
        iLm% = iVal%(2)
        If (iLm% <> 0) Then
            If (i% > 1) Then
                With flxStammdaten4(1)
                    If (iDt% <> iVal%(1)) Then
                        h$ = sDate(iDt%) + vbTab + Format(menge%, "0")
                        menge% = 0
                        .RemoveItem (.Rows - 1)
                        .AddItem h$, 1
                    End If
                End With
            End If
            
            
            With flxStammdaten4(2)
                If (iDt% = iVal%(1)) And (iLief% = iVal%(3)) Then
                    iLm% = iLm% + Val(.TextMatrix(1, 2))
                    .TextMatrix(1, 2) = Format(iLm%, "0")
                Else
                    h2$ = ""
                    Call lif.GetRecord(iVal%(3) + 1)
                    h$ = lif.kurz
                    h$ = Trim$(h$)
                    If (h$ <> "") Then
                        If (Asc(Left$(h$, 1)) >= 32) Then
                            h$ = h$ + " (" + Mid$(Str$(iVal%(3)), 2) + ")"
                            h2$ = h$
                        End If
                    End If
                    
                    h$ = sDate(iVal%(1))
                    h$ = h$ + vbTab + h2$
                    h$ = h$ + vbTab + Format(iVal%(2), "0") + vbTab + "0"
                    
                    .RemoveItem (.Rows - 1)
                    .AddItem h$, 1
                End If
            End With
            
            iDt% = iVal%(1)
            iLm% = iVal%(2)
            iLief% = iVal%(3)
            menge% = menge% + iLm%
            iSum% = iSum% + iLm%
        End If
    Next i%
    
    If (iSum% > 0) Then
        'Ermitteln einer Bestellstaffel
        dBm! = iSum% / .ListCount
        ind% = 1
        For i% = 1 To 9
            If (dBm! >= para.bbm(i%)) And (dBm! <= para.bbm(i% + 1)) Then
                ind% = i%
                Exit For
            End If
        Next i%
    
        txtStammdaten3(7).text = Format(para.bbm(ind%), "0")
        txtStammdaten3(8).text = Format(para.mm(ind%), "0")
    End If
    
    h$ = "0" ' Format(iLief%, "0")
    txtStammdaten3(12).text = h$
    ind% = 0
    With cboStammdaten3(1)
        h$ = "(" + h$ + ")"
        For i% = 0 To (.ListCount - 1)
            If (InStr(.List(i%), h$) > 0) Then
                ind% = i%
                Exit For
            End If
        Next i%
        .ListIndex = ind%
    End With
    
End With

EditAktiv% = True

Call DefErrPop
End Sub

Sub LoescheArtikelAusMerkzettel()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("LoescheArtikelAusMerkzettel")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
Select Case DefErrAnswer(Err.Source, Err.Number, Err.Description, DefErrModul)
Case vbRetry
  Resume
Case vbIgnore
  Resume Next
End Select
End
DefErrEnd:
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Dim i%, j%, l%, ind%, iAnz%, iLm%, iSum%, iDt%, iLief%, iVal%(3), xAktiv%, Erst%
Dim MERKZETTEL_LISTE%
Dim AltRecno&
Dim satz!, dBm!
Dim h$, h2$, AltKey$, match$, ch$, ArtName$, ArtMenge$, ArtMeh$, bText$

Set MerkzettelRec = MerkzettelDB.OpenRecordset("Merkzettel", dbOpenTable)
MerkzettelRec.index = "Pzn"

Erst% = True
With lstMerkzettel
    For i% = 1 To .ListCount
        MerkzettelRec.Bookmark = MerkzettelBookmarks(i%)

        If (Erst%) Then
            MERKZETTEL_LISTE% = FreeFile
            Open "AusMerkz.DAT" For Append As #MERKZETTEL_LISTE%
            h$ = MerkzettelRec!pzn + Format(Now, "DDMMYY")
            Print #MERKZETTEL_LISTE%, h$
            Close #MERKZETTEL_LISTE%
            Erst% = 0
        End If

        MerkzettelRec.Delete
        
'        h$ = .List(i% - 1)
'        For j% = 1 To 4
'            ind% = InStr(h$, vbTab)
'            iVal%(j% - 1) = Val(Left$(h$, ind% - 1))
'            h$ = Mid$(h$, ind% + 1)
'        Next j%
'
'        AltRecno& = iVal%(0)
'        BESORGT.GetRecord (AltRecno& + 1)
'
'        FabsErrf% = BESORGT.IndexDelete(0, AltRecno&, StammdatenPzn$, FabsRecno&)
'        If (FabsErrf% = 0) Then
'            match$ = Left$(BESORGT.text, 6) + BESORGT.pzn + MKDate(BESORGT.dat)
'            'CHR$(0) und \ ersetzen durch Space
'            For j% = 1 To Len(match$)
'                ch$ = Mid$(match$, j%, 1)
'                If (ch$ = Chr$(0)) Or (ch$ = "\") Then
'                    Mid$(match$, j%, 1) = " "
'                End If
'            Next j%
'            FabsErrf% = BESORGT.IndexDelete(1, AltRecno&, match$, FabsRecno&)
'        End If
'        If (FabsErrf% = 0) Then
'            Call BESORGT.DeleteRecord(AltRecno& + 1, Space$(7))
'        Else
'            Call MsgBox("Fehler" + Str$(FabsErrf%) + " beim Löschen aus dem Merkzettel!", vbCritical, "Merkzettel")
'        End If
    Next i%
End With

Call DefErrPop
End Sub

Function fnint%(ByVal x!)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("fnint%")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
Select Case DefErrAnswer(Err.Source, Err.Number, Err.Description, DefErrModul)
Case vbRetry
  Resume
Case vbIgnore
  Resume Next
End Select
End
DefErrEnd:
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
fnint% = Int(x! + (x! > 32767) * 65536)
Call DefErrPop
End Function

Function FNSATZ&(x%)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("FNSATZ&")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
Select Case DefErrAnswer(Err.Source, Err.Number, Err.Description, DefErrModul)
Case vbRetry
  Resume
Case vbIgnore
  Resume Next
End Select
End
DefErrEnd:
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
FNSATZ& = x% - (x% < 0) * 65536!
Call DefErrPop
End Function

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

For i% = 1 To 3
    Load cmdDatei(i%)
Next i%

For i% = 0 To 3
    cmdDatei(i%).Top = 0
    cmdDatei(i%).Left = i% * 900
    cmdDatei(i%).Visible = True
    cmdDatei(i%).ZOrder 1
Next i%

cmdDatei(0).Caption = "&A"
cmdDatei(1).Caption = "&H"
cmdDatei(2).Caption = "&M"
cmdDatei(3).Caption = "&S"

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

Private Function CheckTextDatum%(cText As TextBox, TabInd%)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("CheckTextDatum%")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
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
Static InLostFocus%

CheckTextDatum% = True

If (InLostFocus%) Then
    Call DefErrPop: Exit Function
End If

InLostFocus% = True

With cText
    h$ = Trim(.text)
    If (h$ <> "") Then
        If (iDate(h$) = 0) Then
            If (tabStammdaten.Tab <> TabInd%) Then
                tabStammdaten.Tab = TabInd%
            End If
            Call MsgBox("Bitte ein gültiges Datum eingeben!", vbCritical)
            .Enabled = True
            .SetFocus
            DoEvents
            CheckTextDatum% = 0
        End If
    End If
End With

InLostFocus% = 0

Call DefErrPop
End Function

Private Function CheckTextAltDatum%(cText As TextBox, TabInd%)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("CheckTextAltDatum%")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
Select Case DefErrAnswer(Err.Source, Err.Number, Err.Description, DefErrModul)
Case vbRetry
  Resume
Case vbIgnore
  Resume Next
End Select
End
DefErrEnd:
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Dim ok%, x%, dd%, mm%
Dim h$
Static InLostFocus%

CheckTextAltDatum% = True

If (InLostFocus%) Then
    Call DefErrPop: Exit Function
End If

InLostFocus% = True

With cText
    h$ = Trim(.text)
    If (h$ <> "") Then
        ok% = 0
        If (Len(h$) = 6) Then
            Do
                x% = InStr(h$, " ")
                If (x% > 0) Then Mid$(h$, x%, 1) = "0"
            Loop While x% > 0
            dd% = Val(Mid$(h$, 1, 2))
            mm% = Val(Mid$(h$, 3, 2))
            If (dd% >= 1) And (dd% <= 31) And (mm% >= 1) And (mm% <= 12) Then
                ok% = True
            End If
        End If
        If (ok% = 0) Then
            If (tabStammdaten.Tab <> TabInd%) Then
                tabStammdaten.Tab = TabInd%
            End If
            Call MsgBox("Bitte ein gültiges Datum eingeben!", vbCritical)
            .SetFocus
            DoEvents
            CheckTextAltDatum% = 0
        End If
    End If
End With

InLostFocus% = 0

Call DefErrPop
End Function

Sub TaxeFachInfo()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("TaxeFachInfo")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
Select Case DefErrAnswer(Err.Source, Err.Number, Err.Description, DefErrModul)
Case vbRetry
  Resume
Case vbIgnore
  Resume Next
End Select
End
DefErrEnd:
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Dim i%, ind%, hInd%, Bold%, ZuzFrei%, mw%
Dim h$, h2$, h3$, h4$
Dim TaxeRec2 As Recordset
    
With flxStammdaten(0)
    .Rows = 0
End With

If (Tsatz& > 0) Then
    If (para.Land = "A") Then
        On Error Resume Next

        If (TaxeRec!ArtStatus = "S") Then
            h$ = "Artikel aus der Preisliste gestrichen"
            Call TaxeFachinfoZeile(h$, 0, True)
        End If
        
        h$ = TaxeRec!Gueltig
        h$ = "Gültig ab " + Left$(h$, 2) + "." + Mid$(h$, 3, 2) + "." + Mid$(h$, 5, 2)
        Call TaxeFachinfoZeile(h$, 1)
        
        If (TaxeRec!LicA = "?") Then
            h$ = "Vom Erzeuger nicht lieferbar"
            Call TaxeFachinfoZeile(h$, 3)
        End If
        
        Call ErstattungsKodexZeile

        h$ = ""
        h3$ = ""
        h4$ = ""
        h2$ = Trim(TaxeRec!RezA)
        Bold% = False
        If (h2$ = "++") Then
            h$ = "Rezeptpflicht, wiederholte Abgabe verboten"
            Bold% = True
        ElseIf (Left$(h2$, 1) = "+") Then
            h$ = "Rezeptpflicht, wiederholte Abgabe erlaubt"
        ElseIf (h2$ = "SG") Then
            h$ = "Arzneispezialität unterliegt uneingeschränkt den Suchtgiftbestimmungen"
            Bold% = True
        ElseIf (Left$(h2$, 1) = "A") Then
            h$ = "Mittel zur Applikation von Arzneien: keine Rezeptgebühr"
        ElseIf (Left$(h2$, 1) = "V") Then
            h$ = "Verbandmaterialien: Einhebung einer Rezeptgebühr"
        ElseIf (h2$ = "SD") Then
            h$ = "Desinfektionsmittel: Einhebung einer Rezeptgebühr"
        ElseIf (h2$ = "SH") Then
            h$ = "Heilnahrung: Einhebung einer Rezeptgebühr"
        ElseIf (h2$ = "SM") Then
            h$ = "Moor- und Mineralprodukte: Einhebung einer Rezeptgebühr"
        ElseIf (h2$ = "SR") Then
            h$ = "Reagentien: Einhebung einer Rezeptgebühr"
        ElseIf (Left$(h2$, 1) = "S") Then
            h$ = "Sonstige: Einhebung einer Rezeptgebühr"
        ElseIf (h2$ = "S5") Then
            h$ = "Arzneispezialität mit erleichterten Abgabebestimmungen für Suchtgifte"
            h3$ = "Verschreibung auf Rezept, 5 malige Wiederholung möglich"
        ElseIf (h2$ = "H1") Then
            h$ = "Heilbehelf: Kostenanteil 10% GKK, BKK VA-Bergbau, VA-Eisenbahn, BVA"
            h3$ = "                         20% SVA-Gew. Wi., SVA-Bauern"
        ElseIf (h2$ = "H3") Then
            h$ = "Hilfsmittel: 10% (20%), mindestens S 199.- Kostenanteil"
            h3$ = "             20% SVA-Gew. Wi., SVA-Bauern"
        ElseIf (h2$ = "H2") Then
            h$ = "Heilbehelf: Kostenanteil 10% GKK, BKK VA-Bergbau, VA-Eisenbahn, BVA"
            h3$ = "                         20% SVA-Gew. Wi., SVA-Bauern"
            h4$ = "                         mindestens S 199.- Kostenanteil"
        ElseIf (h2$ = "H4") Then
            h$ = "Hilfsmittel: 10% (20%), mindestens S 199.- Kostenanteil"
            h3$ = "             20% SVA-Gew. Wi., SVA-Bauern"
            h4$ = "             mindestens S 199.- Kostenanteil"
        End If
        If (h$ <> "") Then Call TaxeFachinfoZeile(h$, 4, Bold%)
        If (h3$ <> "") Then Call TaxeFachinfoZeile(h3$, 4, Bold%)
        If (h4$ <> "") Then Call TaxeFachinfoZeile(h4$, 4, Bold%)


        h$ = ""
        h3$ = ""
        h2$ = Trim(TaxeRec!DarForm)
        Bold% = False
        If (h2$ = "SO") Then
            h$ = "siehe Sondervereinbarung zwischen Hauptverband der österr. SVT und"
            h3$ = "  österr. Apothekerkammer betr. Abgabe von Heilbehelfen etc."
        ElseIf (h2$ = "IND") Then
            h$ = "Chefarztpflichtig, ausgenommen bei Vermerk 'IND' auf dem Rezept"
            Bold% = True
        ElseIf (h2$ = "C14") Then
            h$ = "Chefarztpflichtig bis zum 14.Lebensjahr"
        ElseIf (h2$ = "F14") Then
            h$ = "Kassenfrei bis zum 14.Lebensjahr"
        ElseIf (Left$(h2$, 1) = "*") Then
            h$ = "Nicht kassenzulässig, kann jedoch vom Chefarzt bewilligt werden"
            Bold% = True
        ElseIf (h2$ = "F2J") Then
            h$ = "Kassenfrei bis zum 2.Lebensjahr, darüber Chefarztpflichtig"
        ElseIf (h2$ = "AU") Then
            h$ = "Facharzt für Augenheilkunde"
        ElseIf (Left$(h2$, 1) = "D") Then
            h$ = "Facharzt für Haut- und Geschlechtskrankheiten"
        ElseIf (Left$(h2$, 1) = "F") Then
            h$ = "Facharzt für Frauenheilkunde und Geburtshilfe"
        ElseIf (Left$(h2$, 1) = "N") Then
            h$ = "Facharzt für Neurologie und Psychiatrie"
        ElseIf (Left$(h2$, 1) = "U") Then
            h$ = "Facharzt für Urologie"
        ElseIf (h2$ = "VT") Then
            h$ = "Veterinärpräparat"
        ElseIf (h2$ = "VTW") Then
            h$ = "Veterinärpräparat mit Wartezeit"
        ElseIf (h2$ = "A2") Then
            h$ = "gem. Anlage II Gesamtvertrag"
        ElseIf (h2$ = "A3") Then
            h$ = "gem. Anlage III Gesamtvertrag"
        End If
        If (h$ <> "") Then Call TaxeFachinfoZeile(h$, 5, Bold%)
        If (h3$ <> "") Then Call TaxeFachinfoZeile(h3$, 5, Bold%)


        If (Left$(TaxeRec!KasZuA, 1) = "2") Then
            h$ = "Zwei Packungen pro Verschreibung kassenfrei"
            Call TaxeFachinfoZeile(h$, 6)
        End If

        If (Mid$(TaxeRec!KasZuA, 2, 1) = "L") Then
            h$ = "Trockenpräparat, das vor Gebrauch vom Apotheker aufgelöst werden muá"
            Call TaxeFachinfoZeile(h$, 6)
        End If

        If (TaxeRec!VerfallArt = 65) Then   '"A"
            h$ = "Tägliches Ablaufdatum möglich"
            Call TaxeFachinfoZeile(h$, 7)
        End If

        h$ = ""
        h2$ = Trim(TaxeRec!LagerungA)
        If (h2$ = "K") Then
            h$ = "Kühl lagern, 8 bis 15 Grad"
        ElseIf (h2$ = "E") Then
            h$ = "Kühlschranklagerung, 2 bis 8 Grad"
        ElseIf (h2$ = "T") Then
            h$ = "Tiefgekühlt lagern, -15 bis 0 Grad"
        End If
        If (h$ <> "") Then Call TaxeFachinfoZeile(h$, 9)

        hInd% = TaxeRec!Warengruppe
        If (hInd% >= 1) And (hInd% <= 10) Then
            h$ = para.wagr(hInd% - 1)
            Call TaxeFachinfoZeile(h$, 10)
        End If

        h$ = Artikelgruppe$(TaxeRec!VerfallMonate)
        If (h$ <> "") Then Call TaxeFachinfoZeile(h$, 13)
        
        mw% = TaxeRec!MWSTKz
        If (mw% >= 1) And (mw% <= 4) Then
            h$ = Format(para.Mwst(mw%), " 0") + "% Mehrwertsteuer"
            Call TaxeFachinfoZeile(h$)
        End If

        h$ = ""
        h2$ = Trim(TaxeRec!AbgabeBestA)
        If (h2$ = "N") Then
            h$ = "Geltungsarzneimittel mit Preisgenehmigungspflicht"
        ElseIf (h2$ = "M") Then
            h$ = "Apothekeneinkaufspreis mit Vertragsnachlaß"
        ElseIf (h2$ = "*") Then
            h$ = "Arzneimittel ohne Preisgenehmigung"
        ElseIf (h2$ = "S") Then
            h$ = "Zulassung gemäß § 17a AMG"
        End If
        If (h$ <> "") Then Call TaxeFachinfoZeile(h$)

        If (TaxeRec!PreisKzA) Then
            h$ = "Artikel mit 40% Aufschlag"
            Call TaxeFachinfoZeile(h$)
        End If
        

        cmdToolbar(MENU_SF8).Enabled = False
        If (TaxeRec!AutIdemNeu > 0&) Then
            cmdToolbar(MENU_SF8).Enabled = True
        ElseIf (TaxeRec!IdentGruppe > 0) Then
            SQLStr$ = "SELECT * FROM TAXE WHERE IDENTGRUPPE = " + Str$(TaxeRec!IdentGruppe)
            SQLStr$ = SQLStr$ + " and Menge = """ + TaxeRec!menge + """ and Einheit = """ + TaxeRec!einheit + """"
'            SQLStr$ = SQLStr$ + " and Festbetrag = " + Str$(TaxeRec!FestBetrag)
            SQLStr$ = SQLStr$ + " ORDER BY VK"
            Set TaxeRec2 = TaxeDB.OpenRecordset(SQLStr$)
            If Not (TaxeRec2.EOF) Then
                TaxeRec2.MoveLast
                If (TaxeRec2.RecordCount > 1) Then
                    cmdToolbar(MENU_SF8).Enabled = True
                End If
            End If
        End If
        mnuBearbeitenInd(MENU_SF8).Enabled = cmdToolbar(MENU_SF8).Enabled

'
'
'        index = -1;
'        if (!strcmp(Tneu.selbst, "S"))
'          index = 0;
'        else if (!strcmp(Tneu.selbst, "G"))
'          index = 1;
'
'        if (index != -1)  {
'                      gotoxy(9,zeile++);
'          if (index == 0)
'                              cputs("Getränkesteuerpflichtiger Artikel, AVP exkl. Getr„nkesteuer");
'          else if (index == 1)
'                              cputs("Getränkesteuerpflichtiger Artikel, AVP inkl. Getr„nkesteuer");
'                    } /* if */
'
'              if (!strcmp(Tneu.negativ,"A"))  {
'                      gotoxy(9,zeile++);
'                      cputs("Alkoholsteuerpflichtiger Artikel, AVP inkl. Alkoholsteuer");
'              } /* if */
        
    Else
        If (TaxeRec!ArtStatus = "S") Then
            h$ = "Außer Produktion, kann weiterhin abgegeben werden"
            Call TaxeFachinfoZeile(h$, 0, True)
        End If
        
        h$ = TaxeRec!Gueltig
        h$ = "Gültig ab " + Left$(h$, 2) + "." + Mid$(h$, 3, 2) + "." + Mid$(h$, 5, 2)
        Call TaxeFachinfoZeile(h$, 1)
    
'        h$ = ""
'        If (TaxeRec!AlternativPackung > 0) Then
'            If (TaxeRec!AlternativPackung = TaxeRec!pzn) Then
'                h$ = h$ + "preisgünstige alternative Packungsgröße"
'            Else
'                h$ = h$ + "preisgünstige alternative Packungsgröße verfügbar"
'            End If
'        End If
'        If (h$ <> "") Then Call TaxeFachinfoZeile(h$, True)
        
        
        h$ = ""
        Select Case TaxeRec!UeberGh
            Case 1
                h$ = "Nicht über Großhandel zu beziehen"
            Case 2
                h$ = "Lieferung nur an krankenhausversorgende Apotheken"
                Call TaxeFachinfoZeile(h$)
                h$ = "    muß von der Apotheke direkt bestellt werden"
        End Select
        If (h$ <> "") Then Call TaxeFachinfoZeile(h$, 3)
        
        h$ = ""
        Bold% = False
        Select Case TaxeRec!AbgabeBest
            Case 0
                h$ = "Apothekenpflichtiges Arzneimittel (AMPV nach SGB V)"
            Case 1
                h$ = "Rezeptpflichtig (AMPV nach AMG)"
                Bold% = True
            Case 2
                h$ = "Nicht Apothekenpflichtiges Arzneimittel"
            Case 3
                h$ = "Nichtarzneimittel"
            Case 4
                h$ = "Apothekenpflichtiges, nicht Taxpflichtiges Arzneimittel"
            Case 5
                h$ = "Rezeptpflichtiges, nicht Taxpflichtiges Arzneimittel"
                Bold% = True
            Case 6
                h$ = "Rezeptpflichtiges Arzneimittel mit Rezepturzuschlag (AMPV nach AMG)"
                Bold% = True
            Case 7
                h$ = "Apothekenpflichtiges Arzneimittel mit Rezepturzuschlag (AMPV nach SGB V)"
            Case 8
                h$ = "Droge, Chemikalien"
            Case 9
                h$ = "Rezeptpflichtig mit Sonderregelung (AMPV nach AMG)"
        End Select
        If (h$ <> "") Then Call TaxeFachinfoZeile(h$, 4, Bold%)
        
        hInd% = TaxeRec!Warengruppe
        h$ = ""
        Select Case hInd%
            Case 1
    '            h$ = "Arzneimittel"
            Case 17
                h$ = "Lifestyle-Präparat"
            Case 18
                h$ = "Dokumentationspflicht gem. Transfusionsgesetz"
            Case 19
                h$ = "Medizinprodukt"
            Case 2
                h$ = "Anthroposophie, Homöopathie, Phytotherapie (Graue Liste)"
            Case 3
    '            h$ = "Drogen, Chemikalien"
            Case 38
                h$ = "Gefässe"
            Case 39
                h$ = "Substanzen der Hilfstaxe"
            Case 4
                h$ = "Verbandstoffe, Krankenpflege- und Hygieneartikel"
            Case 48
                h$ = "Hilfsmittel"
            Case 49
                h$ = "Hilfsmittel zum Verbrauch"
            Case 7
    '            h$ = "Nichtarzneimittel"
        End Select
        If (h$ <> "") Then Call TaxeFachinfoZeile(h$, 4)
    
        h$ = ""
        If (TaxeRec!BTMKz) Then h$ = "Betäubungsmittel"
        If (h$ <> "") Then Call TaxeFachinfoZeile(h$, 4)
        
        h$ = ""
        Select Case TaxeRec!NegListe
            Case 1
                h$ = "nicht erstattungsfähiges FAM der Negativliste"
            Case 2
                h$ = "eingeschränkt erstattungsfähiges FAM der Negativliste"
        End Select
        If (h$ <> "") Then Call TaxeFachinfoZeile(h$, 5, True)
        
        h$ = ""
        If (TaxeRec!RufKz) Then h$ = "Rückruf/Widerruf"
        If (h$ <> "") Then Call TaxeFachinfoZeile(h$, 5, True)
        
        h$ = ""
        If (TaxeRec!VerfallMonate > 0) Then h$ = "Verfall-Monate: " + Str$(TaxeRec!VerfallMonate)
        If (h$ <> "") Then Call TaxeFachinfoZeile(h$, 7)
        
        h$ = ""
        Select Case TaxeRec!Lagerung
            Case 1
                h$ = "Kühler als 8 Grad lagern"
            Case 2
                h$ = "Kühler als 20 Grad lagern"
            Case 3
                h$ = "Kühler als 25 Grad lagern"
            Case 4
                h$ = "Kühlkette"
        End Select
        If (h$ <> "") Then Call TaxeFachinfoZeile(h$, 9)
        
'        hInd% = TaxeRec!Warengruppe
'        ZuzFrei% = False
'        If ((hInd% >= 10) And (hInd% <> 55)) Then
'            hInd% = hInd% - 10
'            ZuzFrei% = True
'        End If
'        h$ = ""
'        Select Case hInd%
'            Case 0
'                h$ = "Pharmazeutische Spezialitäten, Human"
'            Case 1
'                h$ = "Pharmazeutische Spezialitäten, Veterinär"
'            Case 2
'                h$ = "Homöopathie und Biologie"
'            Case 3
'                h$ = "Diätetika, Kindernahrung"
'            Case 4
'                h$ = "Verbandstoffe, Krankenpflege- und Hygieneartikel"
'            Case 5
'                h$ = "Drogen und Vegetabilien, Chemikalien, Galenika"
'            Case 6
'                h$ = "Pflegendes, drogistisches Sortiment"
'            Case 7
'                h$ = "Technisches, drogistisches Sortiment"
'            Case 8
'                h$ = "Randsortiment (zB: Weine, Spirituosen, Nahrungmittel, ...)"
'            Case 55
'                h$ = "Drogen und Vegetabilien, Chemikalien, Galenika, die sich"
'                Call TaxeFachinfoZeile(h$, 9)
'                h$ = " in der Hilfs-Taxe befinden"
'        End Select
'        If (h$ <> "") Then Call TaxeFachinfoZeile(h$, 10)
'
'        h$ = ""
'        If (Left$(TaxeRec!Zuzahlung, 1) = "9") Then
'            h$ = "    zuzahlungspflichtiges Hilfsmittel"
'        ElseIf (ZuzFrei% = True) Then
'            h$ = "    zuzahlungsfreies Hilfsmittel"
'        End If
'        If (h$ <> "") Then Call TaxeFachinfoZeile(h$, 10)
            
        h$ = ""
        If (TaxeRec!HimiVerbrauch) Then
            h$ = "Hilfsmittel zum Verbrauch"
        End If
        If (h$ <> "") Then Call TaxeFachinfoZeile(h$)
        
        h$ = ""
        Select Case TaxeRec!PreisEmpf
            Case 1
                h$ = "Preisempfehlung"
            Case 2
                h$ = "Fabrikabgabe an Apotheken"
            Case 3
                h$ = "Preis auf Anfrage"
        End Select
        If (h$ <> "") Then Call TaxeFachinfoZeile(h$)
        
        h$ = ""
        Select Case TaxeRec!WarnhinweisKz
            Case 1
                h$ = "Antidiabetika"
            Case 2
                h$ = "Antikoagulantien"
            Case 3
                h$ = "Herzglykoside"
            Case 4
                h$ = "Antihypertonika"
            Case 5
                h$ = "Einnahmevorschrift: vor dem Essen"
            Case 6
                h$ = "Beipackzettel beachten"
            Case 7
                h$ = "Antidiabetica, Antikoagulantien"
            Case 8
                h$ = "Antidiabetika, Herzglykoside"
            Case 9
                h$ = "Antidiabetika, Antihypertonika"
            Case 10
                h$ = "Antidiabetika, Beipackzettel beachten"
            Case 11
                h$ = "Antikoagulantien, Herzglykoside"
            Case 12
                h$ = "Antikoagulantien, Antihypertonika"
            Case 13
                h$ = "Antikoagulantien, Beipackzettel beachten"
            Case 14
                h$ = "Herzglykoside, Antihypertonika"
            Case 15
                h$ = "Herzglykoside, Beipackzettel beachten"
            Case 16
                h$ = "Antihypertonika, Beipackzettel beachten"
            Case 17
                h$ = "Einnahmevorschrift: während des Essens"
            Case 18
                h$ = "Einnahmevorschrift: nach dem Essen"
        End Select
        If (h$ <> "") Then Call TaxeFachinfoZeile(h$)
        
        h$ = ""
        If (TaxeRec!NettoArtKz) Then h$ = "Nettoartikel"
        If (h$ <> "") Then Call TaxeFachinfoZeile(h$)
        
        h$ = ""
        If (TaxeRec!MWSTKz) Then h$ = "reduzierte Mehrwertsteuer"
        If (h$ <> "") Then Call TaxeFachinfoZeile(h$)
        
        h$ = ""
        If (TaxeRec!KlinkPackungKz) Then h$ = "Klinikpackung"
        If (h$ <> "") Then Call TaxeFachinfoZeile(h$)
        
        h$ = ""
        If (TaxeRec!VertriebApoKz) Then h$ = "Vertriebsbindung Apotheke"
        If (h$ <> "") Then Call TaxeFachinfoZeile(h$)
        
        h$ = ""
        If (TaxeRec!MGDAKz) Then h$ = "Marketing Ges. Deutscher Apotheker"
        If (h$ <> "") Then Call TaxeFachinfoZeile(h$)
        
        h$ = ""
        If (TaxeRec!InteraktionenKz) Then h$ = "Interaktion vorhanden"
        If (h$ <> "") Then Call TaxeFachinfoZeile(h$)
        
        ind% = Abs(opToolbar.BigSymbols)
        
'        cmdToolbar(MENU_SF6).Enabled = False
'        If (TaxeRec!AlternativPackung > 0) Then
'            cmdToolbar(MENU_SF6).Enabled = True
'            If (TaxeRec!AlternativPackung = TaxeRec!pzn) Then   'G
'                cmdToolbar(MENU_SF6).Picture = imgToolbar(ind%).ListImages(22).ExtractIcon
'            Else    'g
'                cmdToolbar(MENU_SF6).Picture = imgToolbar(ind%).ListImages(23).ExtractIcon
'            End If
'        End If
'        mnuBearbeitenInd(MENU_SF6).Enabled = cmdToolbar(MENU_SF6).Enabled
    
'        cmdToolbar(MENU_SF7).Enabled = False
'        If (TaxeRec!OriginalPZN > 0) Then
'            cmdToolbar(MENU_SF7).Enabled = True
'            If (TaxeRec!OriginalPZN = TaxeRec!pzn) Then 'i
'                cmdToolbar(MENU_SF7).Picture = imgToolbar(ind%).ListImages(25).ExtractIcon
'            Else    'I
'                cmdToolbar(MENU_SF7).Picture = imgToolbar(ind%).ListImages(24).ExtractIcon
'            End If
'        End If
'        mnuBearbeitenInd(MENU_SF7).Enabled = cmdToolbar(MENU_SF7).Enabled
    
        cmdToolbar(MENU_SF8).Enabled = False
        If (TaxeRec!AutIdemNeu > 0&) Then
            cmdToolbar(MENU_SF8).Enabled = True
        ElseIf (TaxeRec!IdentGruppe > 0) Then
            cmdToolbar(MENU_SF8).Enabled = GibtsOpAutIdem%
        End If
        mnuBearbeitenInd(MENU_SF8).Enabled = cmdToolbar(MENU_SF8).Enabled
    End If
Else
    For i% = MENU_SF8 To MENU_SF8
        cmdToolbar(i%).Enabled = False
        mnuBearbeitenInd(i%).Enabled = cmdToolbar(i%).Enabled
    Next i%
End If
    
With flxStammdaten(0)
    If (.Rows > 0) Then
        .row = 0
    End If
    .Enabled = (.Rows > 0)
End With

Call DefErrPop
End Sub

Sub TaxeFachinfoZeile(h$, Optional FlxInd% = -1, Optional Bold% = False)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("TaxeFachinfoZeile")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
Select Case DefErrAnswer(Err.Source, Err.Number, Err.Description, DefErrModul)
Case vbRetry
  Resume
Case vbIgnore
  Resume Next
End Select
End
DefErrEnd:
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!

With flxStammdaten(0)
    h$ = h$ + vbTab + Format(FlxInd%, "0")
    .AddItem h$
    .row = .Rows - 1
    .col = 0
    .CellFontBold = Bold%
End With

Call DefErrPop
End Sub

Sub ErstattungsKodexZeile()
Dim hInd%, FlxInd%
Dim lCellColor&
Dim h$
    
h$ = ""
hInd% = TaxeRec!ErstattungsFähig
If (hInd% = 0) Then
    h$ = "Wird im Erstattungskodex nicht geführt (No Box)"
ElseIf (hInd% = 1) Then
    lCellColor& = vbGreen
    h$ = "Frei verschreibbar (Green Box)"
ElseIf (hInd% = 2) Then
    lCellColor& = vbYellow
    h$ = "Unter gewissen Voraussetzungen verschreibbar (Yellow Box)"
ElseIf (hInd% = 3) Then
    lCellColor& = vbRed
    h$ = "Chefarztpflichtig (Red Box)"
End If

If (h$ <> "") Then
    With flxStammdaten(0)
        FlxInd% = -1
        h$ = h$ + vbTab + Format(FlxInd%, "0")
        .AddItem h$
        .row = .Rows - 1
        .col = 0
        .CellFontBold = 0
        .CellBackColor = lCellColor&
    End With
End If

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
Dim i%, ind%, lInd%, rInd%, EditRow%, EditCol%, aRow%, m%, aMeng%, iLief%, IstBesorger%
Dim EditModi%(6), FmeInd%, iUbound%
Dim aZr!, zr!
Dim h$, h2$
Dim iFlex As MSFlexGrid
            
EditRow% = EditObj.row
EditCol% = EditObj.col

If (EditObj.Name = flxStammdaten2(0).Name) Then
    FmeInd% = 1
    EditModi(0) = EDIT_DATUM
    EditModi(1) = EDIT_ALLES
    EditModi(2) = EDIT_LIEF
    EditModi(3) = EDIT_GANZ
    EditModi(4) = EDIT_GANZ
    EditModi(5) = EDIT_NNEK_TYP
    EditModi(6) = EDIT_KOMMA
ElseIf (EditObj.Name = flxStammdaten3(1).Name) Then
    FmeInd% = 2
    If (EditObj.index = 1) Then
        EditModi(0) = 19    'EDIT_GANZ_NEGATIV
        EditModi(1) = 19    'EDIT_GANZ_NEGATIV
        EditModi(2) = 19    'EDIT_GANZ_NEGATIV
        EditModi(3) = 19    'EDIT_GANZ_NEGATIV
        EditModi(4) = 19    'EDIT_GANZ_NEGATIV
    End If
ElseIf (EditObj.Name = flxStammdaten4(0).Name) Then
    FmeInd% = 3
    If (EditObj.index < 2) Then
        EditModi(0) = EDIT_DATUM
        EditModi(1) = EDIT_GANZ
    Else
        EditModi(0) = EDIT_DATUM
        EditModi(1) = EDIT_LIEF
        EditModi(2) = EDIT_GANZ
        EditModi(3) = EDIT_GANZ
    End If
ElseIf (EditObj.Name = flxStammdaten5(0).Name) Then
    FmeInd% = 4
    EditModi(0) = EDIT_ALLES
    EditModi(1) = EDIT_PHC_TYP
    EditModi(2) = EDIT_GANZ
    EditModi(3) = EDIT_ALLES
ElseIf (EditObj.Name = flxStammdaten6(0).Name) Then
    FmeInd% = 5
    EditModi(0) = EDIT_GANZ
    EditModi(1) = EDIT_GANZ
    EditModi(2) = EDIT_GANZ
    EditModi(3) = EDIT_GANZ
    EditModi(4) = EDIT_GANZ
End If

EditModus% = EditModi%(EditCol%)

With EditObj
    aRow% = .row
    .row = 0
    .CellFontBold = True
    .row = aRow%
End With

Load frmEdit
With frmEdit
    .Left = picBack(0).Left + tabStammdaten.Left
    .Left = .Left + fmeStammdaten(FmeInd%).Left
    .Left = .Left + EditObj.Left + EditObj.ColPos(EditCol%) + 45
    .Left = .Left + Left + wpara.FrmBorderHeight
    
    .Top = picBack(0).Top + tabStammdaten.Top
    .Top = .Top + fmeStammdaten(FmeInd%).Top
    If (EditModus% >= EDIT_LIEF) Then
        .Top = .Top + EditObj.Top + EditObj.RowHeight(0)
    Else
        .Top = .Top + EditObj.Top + EditObj.RowHeight(0) * (EditRow% - EditObj.TopRow + 1)
    End If
    .Top = .Top + Top + wpara.FrmBorderHeight + wpara.FrmCaptionHeight + wpara.FrmMenuHeight
    
    .Width = EditObj.ColWidth(EditCol%)
    If (EditModus% >= EDIT_LIEF) Then
        .Width = .Width + EditObj.ColWidth(EditCol% + 1)
    End If
    
    If (EditModus% >= EDIT_LIEF) Then
        .Height = EditObj.Height - EditObj.RowHeight(0)
    Else
        .Height = frmEdit.txtEdit.Height
    End If
    
    If (EditModus% = EDIT_NNEK_TYP) Then
        .Width = TextWidth(String(45, "X"))
        .Height = 11 * TextHeight("Äg")
    
        .Left = picBack(0).Left + tabStammdaten.Left
        .Left = .Left + fmeStammdaten(FmeInd%).Left
        .Left = .Left + EditObj.Left + EditObj.Width - .Width
        .Left = .Left + Left + wpara.FrmBorderHeight
    End If
End With

h$ = EditObj.TextMatrix(EditRow%, EditCol%)

If (EditModus% >= EDIT_LIEF) Then
    lInd% = -1
    With frmEdit.lstEdit
        .Height = frmEdit.ScaleHeight
        frmEdit.Height = .Height
        .Width = frmEdit.ScaleWidth
        .Left = 0
        .Top = 0
        
        iLief% = 0
        If (EditModus% = EDIT_NNEK_TYP) Then
            iLief% = Val(Left$(h$, 2))
        Else
            ind% = InStr(h$, "(")
            If (ind% > 0) Then
                h$ = Mid$(h$, ind% + 1)
                h$ = Left$(h$, Len(h$) - 1)
                iLief% = Val(h$)
            End If
        End If
        
        If (EditModus% = EDIT_LIEF) Then
            iUbound% = AnzLiefNamen%
        ElseIf (EditModus% = EDIT_PHC_TYP) Then
            iUbound% = UBound(PhCareTypen) + 1
        Else
            iUbound% = UBound(NnEkTypen) + 1
        End If
        
        .Clear
        For i% = 1 To iUbound%
            If (EditModus% = EDIT_LIEF) Then
                h$ = LiefNamen$(i% - 1)
            ElseIf (EditModus% = EDIT_PHC_TYP) Then
                h$ = PhCareTypen$(i% - 1)
            Else
                h$ = NnEkTypen$(i% - 1)
            End If
            .AddItem h$
            If (iLief% > 0) And (lInd% < 0) Then
                If (EditModus% = EDIT_NNEK_TYP) Then
                    If (iLief% = Val(Left$(h$, 2))) Then
                        lInd% = i% - 1
                    End If
                Else
                    ind% = InStr(h$, "(")
                    If (ind% > 0) Then
                        h$ = Mid$(h$, ind% + 1)
                        If (iLief% = Val(Left$(h$, Len(h$) - 1))) Then
                            lInd% = i% - 1
                        End If
                    End If
                End If
            End If
        Next i%
        If (lInd% < 0) Then
            If (iLief% > 0) Then
                h$ = EditObj.TextMatrix(EditRow%, EditCol%)
                .AddItem h$, 0
            End If

            .ListIndex = 0
        Else
            .ListIndex = lInd%
        End If
        .Visible = True
    End With
Else
    With frmEdit.txtEdit
        .Width = frmEdit.ScaleWidth
        .Left = 0
        .Top = 0
        .text = h$
        .BackColor = vbWhite
        .Visible = True
    End With
End If


frmEdit.Show 1
            
With EditObj
    aRow% = .row
    .row = 0
    .CellFontBold = False
    .row = aRow%
End With

If (EditErg%) Then
    h$ = EditObj.TextMatrix(EditRow%, EditCol%)
    If (h$ <> EditTxt$) Then
        EditAktiv% = True
        If (EditObj.Name = flxStammdaten3(1).Name) Then
            If (EditObj.index = 1) Then
                flxStammdaten6(0).TextMatrix(EditRow%, EditCol%) = EditTxt$
            End If
        ElseIf (EditObj.Name = flxStammdaten4(0).Name) Then
            If (EditObj.index < 2) Then
                StatistikEditAktiv% = True
            End If
        ElseIf (EditObj.Name = flxStammdaten6(0).Name) Then
            If (EditObj.index = 0) Then
                flxStammdaten3(1).TextMatrix(EditRow%, EditCol%) = EditTxt$
            End If
        End If
        EditObj.TextMatrix(EditRow%, EditCol%) = EditTxt$
    
        If (EditModus% = EDIT_PHC_TYP) Then
            If (InStr(EditTxt$, "(3)") > 0) Then
                EditObj.TextMatrix(EditRow%, EditCol% + 1) = "6"
            ElseIf (InStr(EditTxt$, "(5)") > 0) Then
                EditObj.TextMatrix(EditRow%, EditCol% + 1) = "4"
            End If
        End If
    
    End If
    
    
'    If (EditModus% = EDIT_LIEF) Then
'    End If
End If

With EditObj
    If (FmeInd% = 3) And (EditCol% < (.Cols - 2)) Then
        .col = .col + 1
    ElseIf (FmeInd% <> 3) And (EditCol% < (.Cols - 1)) Then
        .col = .col + 1
    ElseIf (EditRow% < (.Rows - 1)) Then
        .row = .row + 1
        .col = .FixedCols
    Else
        SendKeys "{TAB}", True
    End If
End With

Call DefErrPop
End Sub
      
Sub AnzeigeKommentar(AnzeigeText$, AktIndex%)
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
Dim i%, wi%, MaxWi%, ind%, sperren%, spBreite%(3), AnzR%
Dim lNr&
Dim h$, h2$

'h$ = AnzeigeText$
'With picQuittieren
'    .Visible = False
'    .Font.Name = wpara.FontName(0)
'    .Font.Size = wpara.FontSize(0)
'    .Width = flxarbeit(0).Width
'    .Height = flxarbeit(0).Height
'    .Cls
'    .CurrentY = 90
'    MaxWi% = 0
'    spBreite%(0) = 90
'    spBreite%(1) = spBreite%(0) + TextWidth(String(8, "9"))
'    spBreite%(2) = spBreite%(1) + TextWidth(String(38, "X"))
'    AnzR% = 0
'    Do
'        If (h$ = "") Or (AnzR% >= 10) Then
'            Exit Do
'        End If
'        AnzR% = AnzR% + 1
'        ind% = InStr(h$, vbCr)
'        If (ind% > 0) Then
'            h2$ = Left$(h$, ind% - 1)
'            h$ = Mid$(h$, ind% + 1)
'        Else
'            h2$ = h$
'            h$ = ""
'        End If
'
'        .CurrentX = 90
'        For i% = 0 To 2
'            ind% = InStr(h2$, "@")
'            If (ind% > 0) Then
'                .CurrentX = spBreite%(i%)
'                picQuittieren.Print Trim(Left$(h2$, ind% - 1));
'                h2$ = Mid$(h2$, ind% + 1)
'                If (i% = 1) Then
'                    wi% = spBreite%(2) + TextWidth(h2$)
'                End If
'            Else
'                picQuittieren.Print
'                Exit For
'            End If
'        Next i%
'        If (wi% > MaxWi%) Then
'            MaxWi% = wi%
'        End If
'    Loop
'    .Width = MaxWi% + 450
'    .Height = .CurrentY + 150
'
'    .Left = picBack(0).Left '+ flxarbeit(0).Left + flxarbeit(0).ColPos(pos%) - .Width
'
'    .Top = picBack(0).Top
'    .Top = .Top + tabStammdaten.Top + fmeStammdaten(0).Top
'    .Top = .Top + txtStammdaten(AktIndex%).Top + txtStammdaten(AktIndex%).Height + 90
'
'    .Left = picBack(0).Left
'    .Left = .Left + tabStammdaten.Left + fmeStammdaten(0).Left
'    .Left = .Left + lblStammdaten(AktIndex%).Left
'
'    .Visible = True
'End With

h$ = AnzeigeText$
With flxQuittieren
    .Visible = False
    
    .Font.Name = wpara.FontName(0)
    .Font.Size = wpara.FontSize(0)
    
    .Rows = 1
    .FixedRows = 0
    .FixedCols = 0
    
    For i% = 0 To 1
        .ColAlignment(i%) = flexAlignLeftCenter
    Next i%
    
    .ColWidth(0) = TextWidth(String(9, "9"))
    .ColWidth(1) = TextWidth(String(38, "X"))
    .Width = .ColWidth(0) + .ColWidth(1) + 90
    .Height = flxarbeit(0).Height
    
    .Rows = 0
    Do
        If (h$ = "") Or (.Rows >= 15) Then
            Exit Do
        End If
        
        .AddItem " "
        
        ind% = InStr(h$, vbCr)
        If (ind% > 0) Then
            h2$ = Left$(h$, ind% - 1)
            h$ = Mid$(h$, ind% + 1)
        Else
            h2$ = h$
            h$ = ""
        End If
        
        For i% = 0 To 2
            ind% = InStr(h2$, "@")
            If (ind% > 0) Then
                .TextMatrix(.Rows - 1, i%) = Trim(Left$(h2$, ind% - 1))
                h2$ = Mid$(h2$, ind% + 1)
            Else
                Exit For
            End If
        Next i%
    Loop
    .Height = .RowHeight(0) * .Rows + 90
    
    If (AktIndex% < 100) Then
        .Left = picBack(0).Left '+ flxarbeit(0).Left + flxarbeit(0).ColPos(pos%) - .Width
        
        .Top = picBack(0).Top
        .Top = .Top + tabStammdaten.Top + fmeStammdaten(0).Top
        .Top = .Top + txtStammdaten(AktIndex%).Top + txtStammdaten(AktIndex%).Height + 90
        
        .Left = picBack(0).Left
        .Left = .Left + tabStammdaten.Left + fmeStammdaten(0).Left
        .Left = .Left + lblStammdaten(AktIndex%).Left
        
        If (.Top + .Height > picBack(0).Height) Then
            .Top = picBack(0).Top
            .Top = .Top + picBack(0).Height - .Height - 300
            
            .Left = picBack(0).Left
            .Left = .Left + tabStammdaten.Left + fmeStammdaten(0).Left
            .Left = .Left + txtStammdaten(AktIndex%).Left + txtStammdaten(AktIndex%).Width + 300
        End If
    
        .Enabled = Not (txtStammdaten(AktIndex).Locked) And (AktIndex% = 9)
        .TabIndex = txtStammdaten(AktIndex).TabIndex
        .tag = "0"
    Else
        AktIndex% = AktIndex% Mod 100
        .Left = picBack(0).Left '+ flxarbeit(0).Left + flxarbeit(0).ColPos(pos%) - .Width
        
        .Top = picBack(0).Top
        .Top = .Top + tabStammdaten.Top + fmeStammdaten(2).Top
        .Top = .Top + txtStammdaten3(AktIndex%).Top + txtStammdaten3(AktIndex%).Height + 90
        
        .Left = picBack(0).Left
        .Left = .Left + tabStammdaten.Left + fmeStammdaten(2).Left
        .Left = .Left + lblStammdaten3(AktIndex%).Left
        
        If (.Top + .Height > picBack(0).Height) Then
            .Top = picBack(0).Top
            .Top = .Top + picBack(0).Height - .Height - 300
            
            .Left = picBack(0).Left
            .Left = .Left + tabStammdaten.Left + fmeStammdaten(2).Left
            .Left = .Left + txtStammdaten3(AktIndex%).Left + txtStammdaten3(AktIndex%).Width + 300
        End If
        
        .Enabled = Not (txtStammdaten3(AktIndex).Locked) And (AktIndex% = 6)
        .TabIndex = txtStammdaten3(AktIndex).TabIndex
        .tag = "1"
    End If
    
    .ScrollBars = flexScrollBarVertical
    .GridLines = flexGridNone
    
    .FillStyle = flexFillRepeat
    .row = 0
    .col = 0
    .RowSel = .Rows - 1
    .ColSel = .Cols - 1
    .CellBackColor = vbInfoBackground
    .FillStyle = flexFillSingle
    
    .row = 0
    .col = 0
    .ColSel = .Cols - 1
    .SelectionMode = flexSelectionByRow
    .HighLight = flexHighlightWithFocus
    .FocusRect = flexFocusNone
    
    .ZOrder 0
    .Visible = True
    
    .TabStop = False
End With

Call DefErrPop
End Sub

Function InfoTexteAusdruck%()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("InfoTexteAusdruck%")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
Select Case DefErrAnswer(Err.Source, Err.Number, Err.Description, DefErrModul)
Case vbRetry
  Resume
Case vbIgnore
  Resume Next
End Select
End
DefErrEnd:
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Dim i%, j%, ErstZeile%, drucken%, ze%, KuNr%, Y%
Dim Alphabetisch%, ab%, bis%, lauf%, SerienBrief%
Dim AltRecno&, kAltRecno&, uAltRecno&
Dim h$, Key$, AltKey$, kAltKey$, uAltKey$

Dim KuMax%, KundeNeu%, p%, gedruckt%, NextMulti%, InklKopf%, LastInkl%, DruckSortierung%
Dim SollStartMonat%, SERIEN_BRIEF%
Dim ok%, iGeb%, jahr%, NurInTaxe%
Dim proz!
Dim Rabatt#
Dim KunNam$, KunAdr$, h2$, AuswahlKz$, TrennChar1$, TrennChar2$, pzn$

Call StartAnimation(Me, "Ausdruck wird erstellt ...")

Alphabetisch% = True

BezugTitel$ = "Infotexte"

AnzDruckSpalten% = 5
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
    .Titel = "NurTaxe"
    .TypStr = String$(5, "X")
    .Ausrichtung = "Z"
End With

Call InitDruckZeile(True)

DruckSeite% = 0
            

With flxDruckSort
    .Rows = 0
    .Cols = 3
End With

For AktDruckModus% = 0 To 1
    ErstZeile% = True
    ze% = 0
    
    If (AktDruckModus% = 0) Then
    Else
        ab% = 0
        bis% = flxDruckSort.Rows - 1
    End If
    
    lauf% = ab% - 1
    Do
        If (AktDruckModus% = 0) Then
            If (ErstZeile%) Then
                pzn$ = "0000000"
                FabsErrf% = arttext.IndexGeneric(0, pzn$, FabsRecno&)
                FabsErrf% = 0
                ErstZeile% = 0
            Else
                FabsErrf% = arttext.IndexNext(0, AltRecno&, AltKey$, FabsRecno&)
            End If
        
            If (FabsErrf% <> 0) Then
                Exit Do
            End If
            
            AltRecno& = FabsRecno&
            AltKey$ = GetLastKey(7)
            
            pzn$ = AltKey$
        Else
            With flxDruckSort
                lauf% = lauf% + 1
                If (lauf% >= .Rows) Then
                    Exit Do
                End If
                pzn$ = .TextMatrix(lauf%, 0)
            End With
        End If
        
        FabsErrf% = arttext.IndexSearch(0, pzn$, FabsRecno&)
        If (FabsErrf% <> 0) Then
            Exit For
        End If
        
        arttext.GetRecord (FabsRecno& + 1)
        
        drucken% = True
        If (drucken%) Then
            If (ErstZeile%) And (AktDruckModus% = 1) Then
                Call DruckKopf
                ErstZeile% = 0
            End If
            
            NurInTaxe% = 0
            FabsErrf% = ast.IndexSearch(0, pzn$, FabsRecno&)
            If (FabsErrf% = 0) Then
                ast.GetRecord (FabsRecno& + 1)
            Else
                SQLStr$ = "SELECT * FROM TAXE WHERE PZN = " + pzn$
                Set TaxeRec = TaxeDB.OpenRecordset(SQLStr$)
                If (TaxeRec.EOF = False) Then
                    FabsErrf = 0
                    NurInTaxe% = True
                    Call Taxe2ast(pzn$)
                End If
            End If
            
            If (AktDruckModus% = 0) Then
                h2$ = ""
                If (FabsErrf% = 0) Then
                    h2$ = ast.kurz + ast.meng + ast.meh
                End If
                
                h$ = pzn$ + vbTab + h2$ + vbTab
                flxDruckSort.AddItem h$
            Else
                h$ = ast.pzn
                h$ = h$ + vbTab + ast.kurz
                h$ = h$ + vbTab + ast.meng
                h$ = h$ + vbTab + ast.meh
                h$ = h$ + vbTab
                
                If (NurInTaxe%) Then
                    h$ = h$ + Chr$(214)
                End If
                h$ = h$ + vbTab
                
                Call DruckZeile(h$)
            
                Printer.FontSize = DruckFontSize% - 2
                For i% = 0 To 4
                    h$ = Trim(arttext.zusatz(i%))
                    If (h$ <> "") Then
                        h$ = vbTab + h$ + vbTab + vbTab + vbTab
                        Call DruckZeile(h$)
                    End If
                Next i%
                Printer.FontSize = DruckFontSize%
                
                Printer.CurrentY = Printer.CurrentY + 90
                
                If (Printer.CurrentY > Printer.ScaleHeight - 1100) Then
                    Call DruckFuss
                    Call DruckKopf
                End If
            End If
        End If
    Loop
    
    With flxDruckSort
        If (.Rows = 0) Then
            Exit For
        End If
        
        .row = 0
        If (Alphabetisch%) Then
            .col = 1
        End If
        .RowSel = .Rows - 1
        .ColSel = .col
        .Sort = 5
    End With
Next AktDruckModus%

If (ErstZeile% = 0) Then
    Call DruckFuss(False)
    Printer.EndDoc
End If

InfoTexteAusdruck% = Not (ErstZeile%)

Call StopAnimation(Me)

Call DefErrPop
End Function

Sub RefreshTabControls()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("RefreshTabControls")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
Select Case DefErrAnswer(Err.Source, Err.Number, Err.Description, DefErrModul)
Case vbRetry
  Resume
Case vbIgnore
  Resume Next
End Select
End
DefErrEnd:
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Dim i%, j%, TxtHe%, yDiff%, wi%, MaxWi%, iAdd%, x%, spBreite%, iRows%, RowsNeeded%
Dim OrgTab%
Dim h$
Dim c As Control

With tabStammdaten
    OrgTab% = .Tab
    
    For i% = 0 To (.Tabs - 1)
        .TabVisible(i%) = True
    Next i%
End With

Font.Name = wpara.FontName(0)
Font.Size = wpara.FontSize(0)

'If (Ueberschriften%) Then
'    RowsNeeded% = 14
'Else
'    RowsNeeded% = 13
'End If
'For i% = (wpara.FontSize(0)) To 5 Step -1
'    FontName = Font.Name
'    FontSize = i%
'    TxtHe% = TextHeight("Äg") + (120 * wpara.BildFaktor)
'    If ((TxtHe% * RowsNeeded%) < fmeStammdaten(0).Height) Then
'        Exit For
'    End If
'Next i%


On Error Resume Next
For Each c In Controls
'    If (InStr(c.Name, "Stammdaten") > 0) Or (InStr(c.Name, "Section") > 0) Then
    If (c.Container.Name = fmeStammdaten(0).Name) Then
        c.Font.Name = Font.Name
        c.Font.Size = Font.Size 'i%
        
        If (TypeOf c Is TextBox) Or (TypeOf c Is Label) Or (TypeOf c Is CheckBox) Or (TypeOf c Is OptionButton) Or (TypeOf c Is ComboBox) Then
            Font.Name = c.Font.Name
            Font.Size = c.Font.Size
            Font.Bold = c.Font.Bold
            c.Height = TextHeight("Äg") + 60
            If (TypeOf c Is TextBox) Then
            ElseIf (TypeOf c Is Label) Then
                c.Width = TextWidth(c.Caption) + 90
            Else
                c.Width = TextWidth(c.Caption) + 600
            End If
        ElseIf (TypeOf c Is MSFlexGrid) Then
            With c
                .FillStyle = flexFillRepeat
                .row = 0
                .col = 0
                .RowSel = .Rows - 1
                .ColSel = .Cols - 1
                .CellFontSize = Font.Size   'i%
                .FillStyle = flexFillSingle
                .row = .FixedRows
                .col = .FixedCols
            End With
        End If
    End If
Next
On Error GoTo DefErr

txtStammdaten(2).Width = TextWidth(String(7, "X")) + 90
txtStammdaten2(0).Width = TextWidth(String(8, "9")) + 90
txtStammdaten7(0).Width = txtStammdaten2(0).Width
txtStammdaten7(12).Width = TextWidth(String(4, "X")) + 90

If (para.Land = "A") Then
    txtStammdaten(2).Width = TextWidth(String(9, "X")) + 90
End If

TxtHe% = txtStammdaten(0).Height
'yDiff% = (TxtHe% - lblStammdaten(0).Height) / Screen.TwipsPerPixelY
'yDiff% = (yDiff% \ 2) * Screen.TwipsPerPixelY
yDiff% = TxtHe% - lblStammdaten(0).Height
        

Font.Bold = False   ' True

tabStammdaten.Tab = 0

For i% = 0 To 1
    With lblSection(i%)
        .ForeColor = vbGrayText
        .Font.Underline = True
        .Visible = Ueberschriften%
    End With
Next i%

With lblSection(0)
    .Left = wpara.LinksX
    .Top = 2 * wpara.TitelY
    .Caption = "Artikel-Info"
    .Width = TextWidth(.Caption) + 450
End With

MaxWi% = 0
For i% = 0 To 10
    lblStammdaten(i%).Left = wpara.LinksX + 150
    wi% = lblStammdaten(i%).Width
    If (wi% > MaxWi%) Then
        MaxWi% = wi%
    End If
Next i%
txtStammdaten(0).Left = lblStammdaten(0).Left + MaxWi% + 105
txtStammdaten(0).Width = txtStammdaten(2).Width
For i% = 1 To 10
    txtStammdaten(i%).Left = txtStammdaten(i% - 1).Left
    txtStammdaten(i%).Width = txtStammdaten(0).Width
Next i%

If (Ueberschriften%) Then
    lblStammdaten(0).Top = lblSection(0).Top + lblSection(0).Height + (60 * wpara.BildFaktor)
Else
    lblStammdaten(0).Top = lblSection(0).Top
End If
For i% = 1 To 10
    iAdd% = 15
    If (i% = 1) Then
        iAdd% = -TxtHe%
    ElseIf (i% = 2) Or (i% = 8) Then
        iAdd% = 60 * wpara.BildFaktor
    End If
    
    lblStammdaten(i%).Top = lblStammdaten(i% - 1).Top + TxtHe% + iAdd%
Next i%

lblStammdaten(1).Visible = False
txtStammdaten(0).Width = TextWidth("XX") + 90
With txtStammdaten(1)
    .Width = TextWidth("999") + 90
    .Left = txtStammdaten(2).Left + txtStammdaten(2).Width - .Width
End With


x% = txtStammdaten(2).Left + txtStammdaten(2).Width + 900
With lblSection(1)
    .Left = x%
    .Top = 2 * wpara.TitelY
    .Caption = "zus. Taxe-Info"
    .Width = TextWidth(.Caption) + 450
End With

With flxStammdaten(0)
    If (.Rows <= 1) Then
        .Rows = 2
    End If
    .Cols = 2
    .FixedRows = 0
    .FixedCols = 0
    .Left = x% + 150
    .Top = lblStammdaten(0).Top
    
    MaxWi% = fmeStammdaten(0).Width - 300 - .Left
    .Width = TextWidth(String(60, "X"))
    If (.Width > MaxWi%) Then
        .Width = MaxWi%
    End If
    .Height = .RowHeight(0) * 8 + 90
    .ColWidth(0) = .Width - 90
    .ColWidth(1) = 0
    .ScrollBars = flexScrollBarVertical
    .BackColor = lblStammdaten(0).BackColor
End With

MaxWi% = 0
For i% = 11 To 13
    lblStammdaten(i%).Left = x% + 150
    wi% = lblStammdaten(i%).Width
    If (wi% > MaxWi%) Then
        MaxWi% = wi%
    End If
Next i%
txtStammdaten(11).Left = lblStammdaten(11).Left + MaxWi% + 105
txtStammdaten(11).Width = txtStammdaten(0).Width
For i% = 12 To 13
    txtStammdaten(i%).Left = txtStammdaten(i% - 1).Left
    txtStammdaten(i%).Width = txtStammdaten(0).Width
Next i%


lblStammdaten(11).Top = flxStammdaten(0).Top + flxStammdaten(0).Height + (210 * wpara.BildFaktor)
For i% = 12 To 13
    iAdd% = 15
    lblStammdaten(i%).Top = lblStammdaten(i% - 1).Top + TxtHe% + iAdd%
Next i%
wi% = flxStammdaten(0).Left + flxStammdaten(0).Width - txtStammdaten(11).Left
For i% = 11 To 13
    txtStammdaten(i%).Width = wi%
Next i%

If (para.Land = "A") Then
    With flxStammdaten(0)
        .Height = .RowHeight(0) * 11 + 90
    End With
    
    With lblStammdaten(11)
        .Top = flxStammdaten(0).Top
    End With
    With lblStammdaten(12)
        .Top = lblStammdaten(11).Top + TxtHe% + 45
    End With
    
    With lblStammdaten(13)
        .Left = lblStammdaten(10).Left
        .Top = lblStammdaten(10).Top + TxtHe% + 15
        .TabIndex = txtStammdaten(10).TabIndex + 1
        .Caption = " Artikel-&Gruppe"
        .Width = TextWidth(.Caption) + 90
    End With
    With txtStammdaten(13)
        .Left = txtStammdaten(10).Left
        .Width = txtStammdaten(10).Width
        .TabIndex = lblStammdaten(13).TabIndex + 1
    End With
Else
    With lblStammdaten(14)
        .Left = lblStammdaten(10).Left
        .Top = lblStammdaten(10).Top + TxtHe% + 15
'        .TabIndex = txtStammdaten(10).TabIndex + 1
'        .Caption = " Artikel-&Gruppe"
        .Width = TextWidth(.Caption) + 90
    End With
    With txtStammdaten(15)
        .Left = txtStammdaten(10).Left
        .Top = lblStammdaten(14).Top - yDiff%
        .Width = txtStammdaten(10).Width
'        .TabIndex = lblStammdaten(13).TabIndex + 1
    End With
End If

For i% = 0 To 13
    txtStammdaten(i%).Top = lblStammdaten(i%).Top - yDiff%
Next i%

txtStammdaten(9).Width = txtStammdaten(9).Width / 2 - 45
With txtStammdaten(14)
    .Width = txtStammdaten(9).Width
    .Left = txtStammdaten(9).Left + txtStammdaten(9).Width + 90
    .Top = txtStammdaten(9).Top
End With


With fmeSenkrecht(0)
    .Left = txtStammdaten(2).Left + txtStammdaten(2).Width + 450
    .Width = 45
    .Top = lblSection(0).Top
    .Height = txtStammdaten(13).Top + txtStammdaten(13).Height - .Top + 150
    .BackColor = tabStammdaten.BackColor
'    .BorderWidth = 3
End With

'Font.Name = wpara.FontName(1)
'Font.Size = wpara.FontSize(1)

'-------------------------

tabStammdaten.Tab = 1

For i% = 0 To 2
    With lblSection2(i%)
        .ForeColor = vbGrayText
        .Font.Underline = True
        .Visible = Ueberschriften%
    End With
Next i%

With lblSection2(0)
    .Left = wpara.LinksX
    .Top = 2 * wpara.TitelY
    .Caption = "Artikel-Preise"
    .Width = TextWidth(.Caption) + 450
End With

MaxWi% = 0
For i% = 3 To 12
    lblStammdaten2(i%).Left = wpara.LinksX + 150
    wi% = lblStammdaten2(i%).Width
    If (wi% > MaxWi%) Then
        MaxWi% = wi%
    End If
Next i%
lblStammdaten2(0).Left = lblStammdaten2(3).Left + MaxWi% + 105
lblStammdaten2(1).Left = lblStammdaten2(0).Left + TextWidth(String(9, "9")) + 105
lblStammdaten2(2).Left = lblStammdaten2(1).Left + TextWidth(String(9, "9")) + 105

For i% = 0 To 2
    txtStammdaten2(i%).Left = lblStammdaten2(i%).Left
    txtStammdaten2(i% + 3).Left = lblStammdaten2(i%).Left
Next i%
For i% = 6 To 12
    txtStammdaten2(i%).Left = txtStammdaten2(0).Left
Next i%

If (Ueberschriften%) Then
    lblStammdaten2(0).Top = lblSection2(0).Top + lblSection2(0).Height + (60 * wpara.BildFaktor)
Else
    lblStammdaten2(0).Top = lblSection2(0).Top
End If
For i% = 1 To 12
    If (i% < 3) Or (i% = 10) Then
        iAdd% = -TxtHe%
    ElseIf (i% = 3) Then
        iAdd% = -yDiff%
    ElseIf (i% = 6) Then
        iAdd% = -TxtHe% / 2
    ElseIf (i% = 7) Or (i% = 12) Then
        If (para.Land = "D") And (Ueberschriften% = 0) Then
            iAdd% = 30
        Else
            iAdd% = TxtHe% / 3
        End If
    Else
        iAdd% = 30
    End If
    lblStammdaten2(i%).Top = lblStammdaten2(i% - 1).Top + TxtHe% + iAdd%
Next i%

For i% = 0 To 2
    txtStammdaten2(i%).Top = lblStammdaten2(3).Top - yDiff%
    txtStammdaten2(i% + 3).Top = lblStammdaten2(4).Top - yDiff%
Next i%
For i% = 6 To 12
    txtStammdaten2(i%).Top = lblStammdaten2(i%).Top - yDiff%
Next i%

For i% = 1 To 12
    txtStammdaten2(i%).Width = txtStammdaten2(0).Width
Next i%
lblStammdaten2(5).Visible = False

For i% = 0 To 12
    With txtStammdaten2(i%)
        .Enabled = (i% = 3) Or (i% = 4) Or (i% = 5)
        If Not (.Enabled) Then
            .BackColor = lblStammdaten(0).BackColor
        Else
            .BackColor = vbWhite
        End If
    End With
Next i%

With chkStammdaten2(0)
    .Left = lblStammdaten2(3).Left
    .Top = lblStammdaten2(12).Top + lblStammdaten2(12).Height + TxtHe% / 2
'    .Left = lblStammdaten2(2).Left + lblStammdaten2(2).Width - .Width
'    .Top = lblStammdaten2(12).Top
    .Enabled = False
End With
With chkStammdaten2(1)
'    .Left = lblStammdaten2(3).Left
    .Left = chkStammdaten2(0).Left
    .Top = chkStammdaten2(0).Top + chkStammdaten2(0).Height + 15
    .Width = .Width + TextWidth(String(10, "9"))
    .Enabled = False
End With

With lblStammdatenZusatz2(0)
    .Left = txtStammdaten2(1).Left
    .Top = lblStammdaten2(6).Top
End With
With lblStammdatenZusatz2(1)
    .Left = txtStammdaten2(1).Left
    .Top = lblStammdaten2(7).Top
End With
With lblStammdatenZusatz2(2)
    .Left = txtStammdaten2(1).Left
    .Top = lblStammdaten2(11).Top
End With

With cboStammdaten2(0)
    .Left = txtStammdaten2(12).Left
    .Top = txtStammdaten2(12).Top
    .Width = txtStammdaten2(12).Width
    .TabIndex = txtStammdaten2(12).TabIndex + 1
End With
txtStammdaten2(12).Visible = False

x% = txtStammdaten2(2).Left + txtStammdaten2(2).Width + 900
With lblSection2(1)
    .Left = x%
    .Top = 2 * wpara.TitelY
    .Caption = "Apotheke"
    .Width = TextWidth(.Caption) + 450
End With

MaxWi% = 0
For i% = 13 To 14
    lblStammdaten2(i%).Left = x% + 150
    wi% = lblStammdaten2(i%).Width
    If (wi% > MaxWi%) Then
        MaxWi% = wi%
    End If
Next i%
For i% = 13 To 14
    txtStammdaten2(i%).Left = lblStammdaten2(13).Left + MaxWi% + 105
Next i%

lblStammdaten2(13).Top = lblStammdaten2(0).Top
For i% = 14 To 14
    iAdd% = 30
    lblStammdaten2(i%).Top = lblStammdaten2(i% - 1).Top + TxtHe% + iAdd%
Next i%

For i% = 13 To 14
    txtStammdaten2(i%).Top = lblStammdaten2(i%).Top - yDiff%
    txtStammdaten2(i%).Width = txtStammdaten(0).Width
Next i%

With lblSection2(2)
    .Left = lblSection2(1).Left
    .Top = lblStammdaten2(14).Top + lblStammdaten2(13).Height + (450 * wpara.BildFaktor)
    .Caption = "Netto-Netto-AEP"
    .Width = TextWidth(.Caption) + 450
End With

With flxStammdaten2(0)
    .Rows = 6
    .Cols = 7
    .FixedRows = 1
    .FixedCols = 0
    .Left = x% + 150
    
    If (Ueberschriften%) Then
        .Top = lblSection2(2).Top + lblSection2(2).Height + (60 * wpara.BildFaktor)
    Else
        .Top = lblSection2(2).Top
    End If
    
    .FormatString = "<BelegDat|<Beleg|<Lieferant|>LM|>RM|<Herkunft|>NNAep"
        
    .Height = .RowHeight(0) * .Rows + 90
    
    Font.Bold = True
    .ColWidth(0) = TextWidth(String(7, "9"))
    .ColWidth(1) = TextWidth(String(9, "9"))
    .ColWidth(2) = TextWidth(String(9, "X"))
    .ColWidth(3) = TextWidth(String(3, "9"))
    .ColWidth(4) = TextWidth(String(3, "9"))
    .ColWidth(5) = TextWidth(String(18, "X"))
    .ColWidth(6) = TextWidth(String(6, "9"))
    Font.Bold = False
    
    spBreite% = 0
    For i% = 0 To .Cols - 1
        If (.ColWidth(i%) > 0) Then
            .ColWidth(i%) = .ColWidth(i%) + TextWidth("X")
        End If
        spBreite% = spBreite% + .ColWidth(i%)
    Next i%
    .Width = spBreite% + 90
    .ScrollBars = flexScrollBarNone
    .FocusRect = flexFocusNone
    .HighLight = flexHighlightWithFocus
End With

With cboStammdaten2(1)
    .Left = txtStammdaten2(14).Left
    .Top = txtStammdaten2(14).Top
    .Width = TextWidth(String(25, "X"))
    .TabIndex = txtStammdaten2(14).TabIndex + 1
End With
txtStammdaten2(14).Visible = False
txtStammdaten2(13).Width = cboStammdaten2(1).Width


With fmeSenkrecht(1)
    .Left = txtStammdaten2(2).Left + txtStammdaten2(2).Width + 450
    .Width = 45
    .Top = lblSection2(0).Top
    .Height = chkStammdaten2(1).Top + chkStammdaten2(1).Height - .Top + 60
    .BackColor = tabStammdaten.BackColor
'    .BorderWidth = 3
End With


If (para.Land = "A") Then
    lblStammdaten2(2).Caption = "KP"
    With lblStammdaten2(7)
        .Top = lblStammdaten2(6).Top
        .Caption = "AvpMin"
    End With
    With lblStammdaten2(8)
        .Top = lblStammdaten2(7).Top + TxtHe% + 30
        .Caption = "AvpMax"
    End With
    For i% = 7 To 8
        txtStammdaten2(i%).Top = lblStammdaten2(i%).Top - yDiff%
    Next i%
    lblStammdaten2(12).Top = lblStammdaten2(8).Top + TxtHe% + TxtHe% / 2
    cboStammdaten2(0).Top = lblStammdaten2(12).Top - yDiff%

    
    With lblStammdaten2(9)
        .Caption = "&FAP"
        .Top = lblStammdaten2(12).Top
    End With
    With txtStammdaten2(9)
        .Left = cboStammdaten2(0).Left
        .Top = cboStammdaten2(0).Top
    End With

    With lblStammdaten2(12)
        .Top = .Top + 450
    End With
    With cboStammdaten2(0)
        .Top = .Top + 450
    End With

End If


'Font.Name = wpara.FontName(1)
'Font.Size = wpara.FontSize(1)

'--------------------------

tabStammdaten.Tab = 2

For i% = 0 To 3
    With lblSection3(i%)
        .ForeColor = vbGrayText
        .Font.Underline = True
        .Visible = Ueberschriften%
    End With
Next i%

With lblSection3(0)
    .Left = wpara.LinksX
    .Top = 2 * wpara.TitelY
    .Caption = "allg. Lagerdaten"
    .Width = TextWidth(.Caption) + 450
End With

MaxWi% = 0
For i% = 0 To 6
    lblStammdaten3(i%).Left = wpara.LinksX + 150
    wi% = lblStammdaten3(i%).Width
    If (wi% > MaxWi%) Then
        MaxWi% = wi%
    End If
Next i%
txtStammdaten3(0).Left = lblStammdaten3(0).Left + MaxWi% + 300
txtStammdaten3(0).Width = TextWidth(String(14, "9"))
For i% = 1 To 6
    txtStammdaten3(i%).Left = txtStammdaten3(i% - 1).Left
    txtStammdaten3(i%).Width = txtStammdaten3(0).Width
Next i%

If (Ueberschriften%) Then
    lblStammdaten3(0).Top = lblSection3(0).Top + lblSection3(0).Height + (60 * wpara.BildFaktor)
Else
    lblStammdaten3(0).Top = lblSection3(0).Top
End If
For i% = 1 To 5
    iAdd% = 60 * wpara.BildFaktor
    If (i% = 4) Then
        iAdd% = 30
    End If
    lblStammdaten3(i%).Top = lblStammdaten3(i% - 1).Top + TxtHe% + iAdd%
Next i%


With lblSection3(1)
    .Left = lblSection3(0).Left
    .Top = lblStammdaten3(5).Top + lblStammdaten3(5).Height + (450 * wpara.BildFaktor)
    .Caption = "zus. Artikelinfo"
    .Width = TextWidth(.Caption) + 450
End With

If (Ueberschriften%) Then
    lblStammdaten3(6).Top = lblSection3(1).Top + lblSection(1).Height + (60 * wpara.BildFaktor)
Else
    lblStammdaten3(6).Top = lblSection3(1).Top
End If
'For i% = 4 To 5
'    iAdd% = 105
'    lblStammdaten3(i%).Top = lblStammdaten3(i% - 1).Top + TxtHe% + iAdd%
'Next i%

For i% = 0 To 6
    txtStammdaten3(i%).Top = lblStammdaten3(i%).Top - yDiff%
Next i%

txtStammdaten3(6).Width = txtStammdaten3(6).Width / 2 - 45

With lblStammdaten3(14)
    iAdd% = 60 * wpara.BildFaktor
    .Left = wpara.LinksX + 150
    .Top = lblStammdaten3(6).Top + TxtHe% + iAdd%
End With
With txtStammdaten3(14)
    .Width = txtStammdaten3(0).Width
    .Left = txtStammdaten3(0).Left
    .Top = lblStammdaten3(14).Top - yDiff%
End With
With lblStammdaten3(15)
    iAdd% = 60 * wpara.BildFaktor
    .Left = wpara.LinksX + 150
    .Top = lblStammdaten3(14).Top + TxtHe% + iAdd%
End With
With txtStammdaten3(16)
    .Width = txtStammdaten3(0).Width
    .Left = txtStammdaten3(0).Left
    .Top = lblStammdaten3(15).Top - yDiff%
End With

With txtStammdaten3(15)
    .Width = txtStammdaten3(6).Width
    .Left = txtStammdaten3(6).Left + txtStammdaten3(6).Width + 90
    .Top = txtStammdaten3(6).Top
End With




x% = txtStammdaten3(0).Left + txtStammdaten3(0).Width + 900
With lblSection3(2)
    .Left = x%
    .Top = lblSection3(0).Top
    .Caption = "Bestelldaten"
    .Width = TextWidth(.Caption) + 450
End With


'''''''''''''''''''''''''''
MaxWi% = 0
For i% = 9 To 13
    lblStammdaten3(i%).Left = x% + 150
    wi% = lblStammdaten3(i%).Width
    If (wi% > MaxWi%) Then
        MaxWi% = wi%
    End If
Next i%
lblStammdaten3(7).Left = lblStammdaten3(9).Left + MaxWi% + 105
lblStammdaten3(8).Left = lblStammdaten3(7).Left + TextWidth(String(9, "9")) + 105

For i% = 7 To 8
    txtStammdaten3(i%).Left = lblStammdaten3(i%).Left
    txtStammdaten3(i% + 2).Left = lblStammdaten3(i%).Left
Next i%
For i% = 11 To 13
    txtStammdaten3(i%).Left = txtStammdaten3(7).Left
Next i%

If (Ueberschriften%) Then
    lblStammdaten3(7).Top = lblSection3(2).Top + lblSection3(2).Height + (60 * wpara.BildFaktor)
Else
    lblStammdaten3(7).Top = lblSection3(2).Top
End If
For i% = 8 To 12
    If (i% = 8) Then
        iAdd% = -TxtHe%
    ElseIf (i% = 12) Then
        iAdd% = TxtHe% / 2
    Else
        iAdd% = -yDiff%
    End If
    lblStammdaten3(i%).Top = lblStammdaten3(i% - 1).Top + TxtHe% + iAdd%
Next i%

For i% = 7 To 8
    txtStammdaten3(i%).Top = lblStammdaten3(9).Top - yDiff%
    txtStammdaten3(i% + 2).Top = lblStammdaten3(10).Top - yDiff%
Next i%
For i% = 11 To 12
    txtStammdaten3(i%).Top = lblStammdaten3(i%).Top - yDiff%
Next i%

txtStammdaten3(7).Width = txtStammdaten2(0).Width
For i% = 8 To 11
    txtStammdaten3(i%).Width = txtStammdaten3(7).Width
Next i%
With txtStammdaten3(12)
    .Width = txtStammdaten3(10).Left + txtStammdaten3(10).Width - .Left
End With

With lblSection3(3)
    .Left = lblSection3(2).Left
    .Top = lblStammdaten3(12).Top + lblStammdaten3(12).Height + (450 * wpara.BildFaktor)
    .Caption = "Lagerstände"
    .Width = TextWidth(.Caption) + 450
End With

If (Ueberschriften%) Then
    lblStammdaten3(13).Top = lblSection3(3).Top + lblSection3(3).Height + (60 * wpara.BildFaktor)
Else
    lblStammdaten3(13).Top = lblSection3(3).Top
End If
With txtStammdaten3(13)
    .Top = lblStammdaten3(13).Top - yDiff%
    .Width = txtStammdaten3(7).Width
End With

'With flxStammdaten3(1)
'    .Rows = 6
'    .Cols = 4
'    .FixedRows = 1
'    .FixedCols = 0
'    .Left = x% + 150
'
'    If (Ueberschriften%) Then
'        .Top = lblSection3(3).Top + lblSection3(3).Height + (60 * wpara.BildFaktor)
'    Else
'        .Top = lblSection3(3).Top
'    End If
'
'    .FormatString = "<Datum|<Lieferant|>RM|>NR"
'
'    .Height = .RowHeight(0) * .Rows + 90
'
'    Font.Bold = True
'    .ColWidth(0) = TextWidth(String(8, "9"))
'    .ColWidth(1) = TextWidth(String(9, "X"))
'    .ColWidth(2) = TextWidth(String(4, "9"))
'    .ColWidth(3) = TextWidth(String(4, "9"))
'    Font.Bold = False
'
'    spBreite% = 0
'    For i% = 0 To .Cols - 1
'        If (.ColWidth(i%) > 0) Then
'            .ColWidth(i%) = .ColWidth(i%) + TextWidth("X")
'        End If
'        spBreite% = spBreite% + .ColWidth(i%)
'    Next i%
'    .Width = spBreite% + 90
'    .ScrollBars = flexScrollBarNone
'    .FocusRect = flexFocusNone
'    .HighLight = flexHighlightWithFocus
'End With
With flxStammdaten3(1)
    .Rows = 4
    .Cols = 6
    .FixedRows = 1
    .FixedCols = 1
    .Left = x% + 150
    
'    If (Ueberschriften%) Then
'        .Top = lblSection3(3).Top + lblSection3(3).Height + (60 * wpara.BildFaktor)
'    Else
'        .Top = lblSection3(3).Top
'    End If
    .Top = lblStammdaten3(13).Top + TxtHe% + 150
        
    .FormatString = "<VkPlatz|>Ges.|>A|>B|>C|>D"
        
    .Height = .RowHeight(0) * .Rows + 90
    
    Font.Bold = True
    .ColWidth(0) = TextWidth("Lagerstand  ")
    .ColWidth(1) = TextWidth(String(7, "9"))
    For i% = 1 To (.Cols - 1)
        .ColWidth(i%) = TextWidth(String(4, "9"))
    Next i%
    Font.Bold = False
    
    spBreite% = 0
    For i% = 0 To .Cols - 1
        If (.ColWidth(i%) > 0) Then
            .ColWidth(i%) = .ColWidth(i%) + TextWidth("X")
        End If
        spBreite% = spBreite% + .ColWidth(i%)
    Next i%
    .Width = spBreite% + 90
    .ScrollBars = flexScrollBarNone
    .FocusRect = flexFocusNone
    .HighLight = flexHighlightWithFocus
End With


With cboStammdaten3(0)
    .Left = txtStammdaten3(2).Left
    .Top = txtStammdaten3(2).Top
    .Width = txtStammdaten3(2).Width
    .TabIndex = txtStammdaten3(2).TabIndex + 1
End With
txtStammdaten3(2).Visible = False

With cboStammdaten3(1)
    .Left = txtStammdaten3(12).Left
    .Top = txtStammdaten3(12).Top
    .Width = txtStammdaten3(12).Width
End With
txtStammdaten3(12).Visible = False

With fmeSenkrecht(2)
    .Left = txtStammdaten3(0).Left + txtStammdaten3(0).Width + 450
    .Width = 45
    .Top = lblSection(0).Top
    .Height = flxStammdaten3(1).Top + flxStammdaten3(1).Height - .Top + 150
    .BackColor = tabStammdaten.BackColor
'    .BorderWidth = 3
End With


'--------------------------

tabStammdaten.Tab = 3

'For i% = 1 To 2
'    Load lblSection4(i%)
'Next i%
For i% = 0 To 2
    With lblSection4(i%)
        .ForeColor = vbGrayText
        .Font.Underline = True
        .Visible = Ueberschriften%
    End With
Next i%

With flxStammdaten4(0)
    .Rows = 11
    .Left = wpara.LinksX + 150
End With
With flxStammdaten4(1)
    .Rows = 19
End With
With flxStammdaten4(2)
    .Rows = 6
End With


For i% = 0 To 2
    With lblSection4(i%)
        .Top = 2 * wpara.TitelY
        If (i% = 0) Then
            .Caption = "Letzte 10 &Abgaben"
            .Left = wpara.LinksX
        ElseIf (i% = 1) Then
            .Caption = "Letzte 18 &Monate"
            .Left = flxStammdaten4(i% - 1).Left + flxStammdaten4(i% - 1).Width + 450
        Else
'            .Caption = "Letzte &Quartale"
            .Caption = "Letzte Lieferungen"
            .Left = flxStammdaten4(i% - 1).Left + flxStammdaten4(i% - 1).Width + 450
        End If
            
        .Width = TextWidth(.Caption) + 450
    End With

    With flxStammdaten4(i%)
        .Cols = 3
        .FixedRows = 1
        .FixedCols = 0
        
        If (Ueberschriften%) Then
            .Top = lblSection4(0).Top + lblSection4(0).Height + (60 * wpara.BildFaktor)
        Else
            .Top = lblSection4(0).Top
        End If
                
        .Left = lblSection4(i%).Left + 150
        
        iRows% = .Rows
        If (iRows% > 11) Then
            iRows% = 11
        End If
        .Height = .RowHeight(0) * iRows% + 90
        
        Font.Bold = True
        If (i% < 2) Then
            .FormatString = "<Datum|>Menge|"
            
            .ColWidth(0) = TextWidth(String(8, "X"))
            .ColWidth(1) = TextWidth(String(8, "X"))
            .ColWidth(2) = wpara.FrmScrollHeight
        Else
            .FormatString = "<Datum|<Lieferant|>RM|>NR|"
            
            .ColWidth(0) = TextWidth(String(8, "9"))
            .ColWidth(1) = TextWidth(String(8, "X"))
            .ColWidth(2) = TextWidth(String(4, "9"))
            .ColWidth(3) = TextWidth(String(4, "9"))
            .ColWidth(4) = 0    'wpara.FrmScrollHeight
        End If
        Font.Bold = False
        
        spBreite% = 0
        For j% = 0 To .Cols - 1
            If (.ColWidth(j%) > 0) And (j% < (.Cols - 1)) Then
                .ColWidth(j%) = .ColWidth(j%) + TextWidth("X")
            End If
            spBreite% = spBreite% + .ColWidth(j%)
        Next j%
        .Width = spBreite% + 90
        
        .ScrollBars = flexScrollBarVertical
        .FocusRect = flexFocusNone
        .HighLight = flexHighlightWithFocus
    End With
Next i%
'--------------------------

tabStammdaten.Tab = 4

'For i% = 1 To 3
'    Load lblSection5(i%)
'Next i%
For i% = 0 To 0
    With lblSection5(i%)
        .ForeColor = vbGrayText
        .Font.Underline = True
        .Visible = Ueberschriften%
    End With
Next i%

With lblSection5(0)
    .Left = wpara.LinksX
    .Top = 2 * wpara.TitelY
    .Caption = "PhCare"
    .Width = TextWidth(.Caption) + 450
End With

MaxWi% = 0
For i% = 0 To 1
    lblStammdaten5(i%).Left = wpara.LinksX + 150
    wi% = lblStammdaten5(i%).Width
    If (wi% > MaxWi%) Then
        MaxWi% = wi%
    End If
Next i%
txtStammdaten5(0).Left = lblStammdaten5(0).Left + MaxWi% + 300
For i% = 1 To 1
    txtStammdaten5(i%).Left = txtStammdaten5(i% - 1).Left
    txtStammdaten5(i%).Width = txtStammdaten5(0).Width
Next i%

If (Ueberschriften%) Then
    lblStammdaten5(0).Top = lblSection5(0).Top + lblSection5(0).Height + (60 * wpara.BildFaktor)
Else
    lblStammdaten5(0).Top = lblSection5(0).Top
End If
For i% = 1 To 1
    iAdd% = 60 * wpara.BildFaktor
    lblStammdaten5(i%).Top = lblStammdaten5(i% - 1).Top + TxtHe% + iAdd%
Next i%

For i% = 0 To 1
    txtStammdaten5(i%).Top = lblStammdaten5(i%).Top - yDiff%
Next i%

With flxStammdaten5(0)
    .Rows = 10
    .Cols = 4
    .FixedRows = 1
    .FixedCols = 0
    .Left = txtStammdaten5(0).Left
    .Top = lblStammdaten5(1).Top
    
    .FormatString = "<Bezeichnung|<Typ|<Breite|<Eingabevorschlag"
        
    .Height = .RowHeight(0) * .Rows + 90
    
    Font.Bold = True
    .ColWidth(0) = TextWidth(String(15, "X"))
    .ColWidth(1) = TextWidth(String(10, "X"))
    .ColWidth(2) = TextWidth(String(7, "9"))
    .ColWidth(3) = TextWidth(String(20, "X"))
    Font.Bold = False
    
    spBreite% = 0
    For i% = 0 To .Cols - 1
        If (.ColWidth(i%) > 0) Then
            .ColWidth(i%) = .ColWidth(i%) + TextWidth("X")
        End If
        spBreite% = spBreite% + .ColWidth(i%)
    Next i%
    .Width = spBreite% + 90
    .ScrollBars = flexScrollBarNone
    .FocusRect = flexFocusNone
    .HighLight = flexHighlightWithFocus
End With
txtStammdaten5(1).Visible = False

'--------------------------

tabStammdaten.Tab = 5

For i% = 0 To 1
    With lblSection6(i%)
        .ForeColor = vbGrayText
        .Font.Underline = True
        .Visible = Ueberschriften%
    End With
Next i%

With lblSection6(0)
    .Left = wpara.LinksX
    .Top = 2 * wpara.TitelY
    .Caption = "Aufteilung Vk-Lager"
    .Width = TextWidth(.Caption) + 450
End With

With flxStammdaten6(0)
    .Rows = 4
    .Cols = 6
    .FixedRows = 1
    .FixedCols = 1
    .Left = wpara.LinksX + 150
    
    If (Ueberschriften%) Then
        .Top = lblSection6(0).Top + lblSection6(0).Height + (60 * wpara.BildFaktor)
    Else
        .Top = lblSection6(0).Top
    End If
    
    .FormatString = "<VkPlatz|>Ges.|>A|>B|>C|>D"
        
    .Height = .RowHeight(0) * .Rows + 90
    
    Font.Bold = True
    .ColWidth(0) = TextWidth("Lagerstand  ")
    .ColWidth(1) = TextWidth(String(7, "9"))
    For i% = 1 To (.Cols - 1)
        .ColWidth(i%) = TextWidth(String(4, "9"))
    Next i%
    Font.Bold = False
    
    spBreite% = 0
    For i% = 0 To .Cols - 1
        If (.ColWidth(i%) > 0) Then
            .ColWidth(i%) = .ColWidth(i%) + TextWidth("X")
        End If
        spBreite% = spBreite% + .ColWidth(i%)
    Next i%
    .Width = spBreite% + 90
    .ScrollBars = flexScrollBarNone
    .FocusRect = flexFocusNone
    .HighLight = flexHighlightWithFocus
End With

With lblSection6(1)
    .Left = lblSection6(0).Left
    .Top = flxStammdaten6(0).Top + flxStammdaten6(0).Height + (450 * wpara.BildFaktor)
    .Caption = "Filial-Lagerstände"
    .Width = TextWidth(.Caption) + 450
End With

With flxStammdaten6(1)
    .Rows = 4
    .Cols = 2
    .FixedRows = 1
    .FixedCols = 1
    .Left = wpara.LinksX + 150
    
    If (Ueberschriften%) Then
        .Top = lblSection6(1).Top + lblSection6(1).Height + (60 * wpara.BildFaktor)
    Else
        .Top = lblSection6(1).Top
    End If
    
    .FormatString = "<Filiale|>Ges."
        
    .Height = .RowHeight(0) * .Rows + 90
    
    Font.Bold = True
    .ColWidth(0) = TextWidth("Lagerstand  ")
    .ColWidth(1) = TextWidth(String(7, "9"))
    For i% = 1 To (.Cols - 1)
        .ColWidth(i%) = TextWidth(String(4, "9"))
    Next i%
    Font.Bold = False
    
    spBreite% = 0
    For i% = 0 To .Cols - 1
        If (.ColWidth(i%) > 0) Then
            .ColWidth(i%) = .ColWidth(i%) + TextWidth("X")
        End If
        spBreite% = spBreite% + .ColWidth(i%)
    Next i%
    .Width = spBreite% + 90
    .ScrollBars = flexScrollBarNone
    .FocusRect = flexFocusNone
    .HighLight = flexHighlightWithFocus
End With

'-------------------------

tabStammdaten.Tab = 6

For i% = 0 To 2
    With lblSection7(i%)
        .ForeColor = vbGrayText
        .Font.Underline = True
        .Visible = Ueberschriften%
    End With
Next i%

With lblSection7(0)
    .Left = wpara.LinksX
    .Top = 2 * wpara.TitelY
    .Caption = "Artikel-Preise"
    .Width = TextWidth(.Caption) + 450
End With

MaxWi% = 0
For i% = 3 To 11
    lblStammdaten7(i%).Left = wpara.LinksX + 150
    wi% = lblStammdaten7(i%).Width
    If (wi% > MaxWi%) Then
        MaxWi% = wi%
    End If
Next i%
lblStammdaten7(0).Left = lblStammdaten7(3).Left + MaxWi% + 105
lblStammdaten7(1).Left = lblStammdaten7(0).Left + TextWidth(String(9, "9")) + 105
lblStammdaten7(2).Left = lblStammdaten7(1).Left + TextWidth(String(9, "9")) + 105

If (Ueberschriften%) Then
    lblStammdaten7(0).Top = lblSection7(0).Top + lblSection7(0).Height + (60 * wpara.BildFaktor)
Else
    lblStammdaten7(0).Top = lblSection7(0).Top
End If
For i% = 1 To 6
    If (i% < 3) Then
        iAdd% = -TxtHe%
    ElseIf (i% = 3) Then
        iAdd% = 0
    ElseIf (i% = 4) Or (i% = 6) Then
        iAdd% = TxtHe% / 2
    Else
        iAdd% = 30
    End If
    lblStammdaten7(i%).Top = lblStammdaten7(i% - 1).Top + TxtHe% + iAdd%
Next i%



With lblSection7(1)
    .Left = lblSection7(0).Left
    .Top = lblStammdaten7(6).Top + lblStammdaten7(6).Height + (450 * wpara.BildFaktor)
    .Caption = "Artikel-Info"
    .Width = TextWidth(.Caption) + 450
End With

If (Ueberschriften%) Then
    lblStammdaten7(7).Top = lblSection7(1).Top + lblSection7(1).Height + (60 * wpara.BildFaktor)
Else
    lblStammdaten7(7).Top = lblSection7(1).Top
End If

For i% = 8 To 11
    If (i% = 8) Then
        iAdd% = -TxtHe%
    Else
        iAdd% = 30
    End If
    lblStammdaten7(i%).Top = lblStammdaten7(i% - 1).Top + TxtHe% + iAdd%
Next i%

lblStammdaten7(8).Visible = False


For i% = 0 To 2
    txtStammdaten7(i%).Left = lblStammdaten7(i%).Left
Next i%
For i% = 3 To 11
    txtStammdaten7(i%).Left = txtStammdaten7(0).Left
Next i%

For i% = 0 To 2
    txtStammdaten7(i%).Top = lblStammdaten7(3).Top - yDiff%
Next i%
For i% = 3 To 11
    txtStammdaten7(i%).Top = lblStammdaten7(i%).Top - yDiff%
Next i%

txtStammdaten7(3).Visible = False
For i% = 1 To 11
    txtStammdaten7(i%).Width = txtStammdaten7(0).Width
Next i%
txtStammdaten7(7).Width = TextWidth("XX") + 90
With txtStammdaten7(8)
    .Width = TextWidth("9999") + 90
    .Left = txtStammdaten7(9).Left + txtStammdaten7(9).Width - .Width
End With

With lblStammdatenZusatz7(0)
    .Left = txtStammdaten7(0).Left + txtStammdaten7(0).Width + 150
    .Top = lblStammdaten7(5).Top
End With

With cboStammdaten7(0)
    .Left = txtStammdaten7(6).Left
    .Top = txtStammdaten7(6).Top
    .Width = txtStammdaten7(6).Width
    .TabIndex = txtStammdaten7(6).TabIndex + 1
End With
txtStammdaten7(6).Visible = False


x% = txtStammdaten7(2).Left + txtStammdaten7(2).Width + 900
With lblSection7(2)
    .Left = x%
    .Top = 2 * wpara.TitelY
    .Caption = "zus. Info"
    .Width = TextWidth(.Caption) + 450
End With

MaxWi% = 0
For i% = 12 To 23
    lblStammdaten7(i%).Left = x% + 150
    wi% = lblStammdaten7(i%).Width
    If (wi% > MaxWi%) Then
        MaxWi% = wi%
    End If
Next i%
For i% = 12 To 23
    txtStammdaten7(i%).Left = lblStammdaten7(12).Left + MaxWi% '+ 105
Next i%

lblStammdaten7(12).Top = lblStammdaten7(0).Top
For i% = 13 To 23
    iAdd% = 30
    lblStammdaten7(i%).Top = lblStammdaten7(i% - 1).Top + TxtHe% + iAdd%
Next i%

For i% = 12 To 23
    txtStammdaten7(i%).Top = lblStammdaten7(i%).Top - yDiff%
    txtStammdaten7(i%).Width = txtStammdaten7(12).Width
Next i%


x% = txtStammdaten7(12).Left + txtStammdaten7(12).Width + 600

MaxWi% = 0
For i% = 24 To 25
    lblStammdaten7(i%).Left = x% '+ 150
    wi% = lblStammdaten7(i%).Width
    If (wi% > MaxWi%) Then
        MaxWi% = wi%
    End If
Next i%
For i% = 24 To 25
    txtStammdaten7(i%).Left = lblStammdaten7(24).Left + MaxWi% '+ 105
Next i%

lblStammdaten7(24).Top = lblStammdaten7(12).Top
For i% = 25 To 25
    iAdd% = 30
    lblStammdaten7(i%).Top = lblStammdaten7(i% - 1).Top + TxtHe% + iAdd%
Next i%

For i% = 24 To 25
    txtStammdaten7(i%).Top = lblStammdaten7(i%).Top - yDiff%
    txtStammdaten7(i%).Width = txtStammdaten7(12).Width
Next i%



'
'With lblSection2(2)
'    .Left = lblSection2(1).Left
'    .Top = lblStammdaten2(14).Top + lblStammdaten2(13).Height + 600
'    .Caption = "Netto-Netto-AEP"
'    .Width = TextWidth(.Caption) + 450
'End With
'
'With flxStammdaten2(0)
'    .Rows = 6
'    .Cols = 6
'    .FixedRows = 1
'    .FixedCols = 0
'    .Left = x% + 150
'
'    If (Ueberschriften%) Then
'        .Top = lblSection2(2).Top + lblSection2(2).Height + 150
'    Else
'        .Top = lblSection2(2).Top
'    End If
'
'    .FormatString = "<BelegDat|<Beleg|<Lieferant|>LM|>RM|>NNAep"
'
'    .Height = .RowHeight(0) * .Rows + 90
'
'    Font.Bold = True
'    .ColWidth(0) = TextWidth(String(8, "9"))
'    .ColWidth(1) = TextWidth(String(9, "9"))
'    .ColWidth(2) = TextWidth(String(8, "X"))
'    .ColWidth(3) = TextWidth(String(3, "9"))
'    .ColWidth(4) = TextWidth(String(3, "9"))
'    .ColWidth(5) = TextWidth(String(6, "9"))
'    Font.Bold = False
'
'    spBreite% = 0
'    For i% = 0 To .Cols - 1
'        If (.ColWidth(i%) > 0) Then
'            .ColWidth(i%) = .ColWidth(i%) + TextWidth("X")
'        End If
'        spBreite% = spBreite% + .ColWidth(i%)
'    Next i%
'    .Width = spBreite% + 90
'    .ScrollBars = flexScrollBarNone
'    .FocusRect = flexFocusNone
'    .HighLight = flexHighlightWithFocus
'End With
'
'With cboStammdaten2(1)
'    .Left = txtStammdaten2(14).Left
'    .Top = txtStammdaten2(14).Top
'    .Width = TextWidth(String(18, "X"))
'    .TabIndex = txtStammdaten2(14).TabIndex + 1
'End With
'txtStammdaten2(14).Visible = False
'txtStammdaten2(13).Width = cboStammdaten2(1).Width


With fmeSenkrecht(6)
    .Left = txtStammdaten7(2).Left + txtStammdaten7(2).Width + 450
    .Width = 45
    .Top = lblSection7(0).Top
    .Height = txtStammdaten7(11).Top + txtStammdaten7(11).Height - .Top + 60
    .BackColor = tabStammdaten.BackColor
'    .BorderWidth = 3
End With


If (para.Land = "A") Then
'    lblStammdaten2(2).Caption = "KP"
'    With lblStammdaten2(7)
'        .Top = lblStammdaten2(6).Top
'        .Caption = "AvpMin"
'    End With
'    With lblStammdaten2(8)
'        .Top = lblStammdaten2(7).Top + TxtHe% + 30
'        .Caption = "AvpMax"
'    End With
'    For i% = 7 To 8
'        txtStammdaten2(i%).Top = lblStammdaten2(i%).Top - yDiff%
'    Next i%
'    lblStammdaten2(12).Top = lblStammdaten2(8).Top + TxtHe% + TxtHe% / 2
'    cboStammdaten2(0).Top = lblStammdaten2(12).Top - yDiff%
End If


'Font.Name = wpara.FontName(1)
'Font.Size = wpara.FontSize(1)

'--------------------------


Font.Name = wpara.FontName(1)
Font.Size = wpara.FontSize(1)

With tabStammdaten
    For i% = 0 To (.Tabs - 1)
        .TabVisible(i%) = .TabEnabled(i%)
    Next i%

    .Tab = OrgTab%
End With


Call DefErrPop
End Sub

Function Artikelgruppe$(ag%)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("Artikelgruppe$")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
Select Case DefErrAnswer(Err.Source, Err.Number, Err.Description, DefErrModul)
Case vbRetry
  Resume
Case vbIgnore
  Resume Next
End Select
End
DefErrEnd:
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Dim i%, ARTGRUPPEN_ID%, x%
Dim h$, z$, AgNeu$, ret$

ret$ = ""

h$ = "ARTGRP.DAT"
If (Dir$(h$) <> "") Then
    ARTGRUPPEN_ID% = FreeFile
    Open h$ For Input As #ARTGRUPPEN_ID%
    Do
        If (EOF(ARTGRUPPEN_ID%)) Then
            Exit Do
        End If
        Line Input #ARTGRUPPEN_ID%, z$
        If (ag% < 0) Then
            ret$ = ret$ + Left$(z$, 2) + "@" + Mid$(z$, 4) + "@" + vbCr
        ElseIf (Val(Left$(z$, 2)) = ag%) Then
            ret$ = Mid$(z$, 4)
            Exit Do
        End If
    Loop
    Close #ARTGRUPPEN_ID%
End If

Artikelgruppe$ = ret$

Call DefErrPop
End Function

Function GetMindestAnsatz!(MinCode$)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("GetMindestAnsatz!")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
Select Case DefErrAnswer(Err.Source, Err.Number, Err.Description, DefErrModul)
Case vbRetry
  Resume
Case vbIgnore
  Resume Next
End Select
End
DefErrEnd:
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Dim ret!

If MinCode$ = "1" Then
    '1 Code nur für Wasser
    ret! = 5
Else
    'alle anderen
    ret! = 30
End If

GetMindestAnsatz! = ret!

Call DefErrPop
End Function

Function ArtikelAufLagernehmen%()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("ArtikelAufLagernehmen%")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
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
Dim OrgAsatz&, OrgSsatz&

ret% = 0

If (StammdatenModus% > 0) And (Hsatz& = 0) Then
    Hsatz& = 1
    ret% = True
ElseIf (Asatz& > 0) And (Ssatz& > 0) Then
Else
    OrgAsatz& = Asatz&
    OrgSsatz& = Ssatz&
    
    ArtikelAusMerkzettel% = 1
    frmInStamm.Show 1
    
    If (OrgAsatz& <> Asatz&) Or (OrgSsatz& <> Ssatz&) Then
        ret% = True
    End If
End If

ArtikelAufLagernehmen% = ret%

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

    erg% = 0
    If (pzn$ <> "") Then
        erg% = artstat.StatistikRechnen(pzn$)
    End If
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

Sub MachEtiketten()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("MachEtiketten")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
Select Case DefErrAnswer(Err.Source, Err.Number, Err.Description, DefErrModul)
Case vbRetry
  Resume
Case vbIgnore
  Resume Next
End Select
End
DefErrEnd:
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Dim pp%, ppMax%, ppGes%
Dim etik As clsEtiketten

pp% = 0
If (Asatz& > 0) And (Ssatz& > 0) Then
    If (StammdatenPzn$ <> "9999999") And (ass.poslag > 0) Then
        pp% = PosArtikel%
    End If
End If
If (pp%) Then
    pp% = Abs(MsgBox("Etiketten für diesen Artikel erzeugen?", vbQuestion Or vbYesNo Or vbDefaultButton1) = vbYes)
End If

If (pp% = 0) Then
    Call DefErrPop: Exit Sub
End If

Set etik = New clsEtiketten

etik.OpenDatei
If (etik.DateiLen = 0) Then
    etik.ErstMax = 0
    etik.erstges = 0
    etik.erstrest = String(etik.DateiLen, 0)
    etik.PutRecord (1)
End If

Call etik.SatzLock(1)
Call etik.GetRecord(1)
ppMax% = etik.ErstMax
ppGes% = etik.erstges

etik.pzn = StammdatenPzn$
etik.menge = ass.poslag
etik.druck = " "
etik.zusatz = "  "
etik.Asatz = 0
etik.Lief = 0
etik.datum = 0
etik.knr = 0    'String(2, 0)
etik.rest = String(44, 0)
ppMax% = ppMax% + 1
etik.PutRecord (ppMax% + 1)
ppGes% = ppGes% + ass.poslag

Call etik.GetRecord(1)
etik.ErstMax = ppMax%
etik.erstges = ppGes%
Call etik.PutRecord(1)
Call etik.SatzUnLock(1)

etik.CloseDatei

Call DefErrPop
End Sub


