VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "msflxgrd.ocx"
Object = "{6B7E6392-850A-101B-AFC0-4210102A8DA7}#1.3#0"; "COMCTL32.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Object = "{FE0065C0-1B7B-11CF-9D53-00AA003C9CB6}#1.1#0"; "COMCT232.OCX"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{65ED66DD-4DAA-499D-95C5-98B8A92C2A2B}#63.0#0"; "nlbutton.ocx"
Begin VB.Form frmnlArtStamm 
   Caption         =   "Matchcode - Auswahl"
   ClientHeight    =   12810
   ClientLeft      =   -645
   ClientTop       =   1500
   ClientWidth     =   18315
   Icon            =   "nlArtStamm.frx":0000
   KeyPreview      =   -1  'True
   ScaleHeight     =   12810
   ScaleWidth      =   18315
   Begin VB.PictureBox picPopUp 
      Appearance      =   0  '2D
      AutoRedraw      =   -1  'True
      BackColor       =   &H80000014&
      BorderStyle     =   0  'Kein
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
      Height          =   1095
      Left            =   9720
      ScaleHeight     =   1095
      ScaleWidth      =   1935
      TabIndex        =   174
      TabStop         =   0   'False
      Top             =   10920
      Visible         =   0   'False
      Width           =   1935
   End
   Begin VB.PictureBox picTemp 
      Height          =   375
      Left            =   17040
      ScaleHeight     =   315
      ScaleWidth      =   915
      TabIndex        =   64
      TabStop         =   0   'False
      Top             =   360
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
      Left            =   17040
      ScaleHeight     =   360
      ScaleWidth      =   1095
      TabIndex        =   63
      TabStop         =   0   'False
      Top             =   0
      Visible         =   0   'False
      Width           =   1095
   End
   Begin VB.ListBox lstMerkzettel 
      Height          =   255
      Left            =   1680
      Sorted          =   -1  'True
      TabIndex        =   62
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
      TabIndex        =   60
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
      TabIndex        =   56
      TabStop         =   0   'False
      Top             =   0
      Visible         =   0   'False
      Width           =   855
   End
   Begin VB.PictureBox picAnimationBack 
      Appearance      =   0  '2D
      AutoRedraw      =   -1  'True
      BackColor       =   &H80000018&
      ForeColor       =   &H80000008&
      Height          =   2400
      Left            =   3120
      ScaleHeight     =   2370
      ScaleWidth      =   4905
      TabIndex        =   49
      Top             =   9840
      Visible         =   0   'False
      Width           =   4935
      Begin ComCtl2.Animation aniAnimation 
         Height          =   1095
         Left            =   2280
         TabIndex        =   50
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
         TabIndex        =   51
         Top             =   180
         Width           =   5355
      End
   End
   Begin VB.ListBox lstSortierung 
      Height          =   255
      Left            =   2760
      Sorted          =   -1  'True
      TabIndex        =   46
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
      TabIndex        =   45
      Top             =   120
      Visible         =   0   'False
      Width           =   855
   End
   Begin VB.PictureBox picSave 
      Height          =   1095
      Left            =   10680
      ScaleHeight     =   1035
      ScaleWidth      =   915
      TabIndex        =   44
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
      TabIndex        =   42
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
         TabIndex        =   43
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
      Height          =   12360
      Index           =   0
      Left            =   480
      ScaleHeight     =   12360
      ScaleWidth      =   13995
      TabIndex        =   39
      TabStop         =   0   'False
      Top             =   0
      Width           =   14000
      Begin VB.PictureBox picStammdatenBack 
         Height          =   6735
         Index           =   1
         Left            =   3120
         ScaleHeight     =   6675
         ScaleWidth      =   9195
         TabIndex        =   67
         Top             =   3480
         Width           =   9255
         Begin VB.CheckBox chkStammdaten2 
            Caption         =   "Hersteller-Rabatt"
            Height          =   375
            Index           =   1
            Left            =   3360
            TabIndex        =   102
            Top             =   3240
            Width           =   3015
         End
         Begin VB.CheckBox chkStammdaten2 
            Caption         =   "Apotheken-Rabatt"
            Height          =   375
            Index           =   0
            Left            =   3360
            TabIndex        =   101
            Top             =   2760
            Width           =   5535
         End
         Begin VB.ComboBox cboStammdaten2 
            Height          =   315
            Index           =   0
            Left            =   4200
            Style           =   2  'Dropdown-Liste
            TabIndex        =   100
            Top             =   1920
            Width           =   1935
         End
         Begin VB.ComboBox cboStammdaten2 
            Height          =   315
            Index           =   1
            Left            =   4200
            Style           =   2  'Dropdown-Liste
            TabIndex        =   99
            Top             =   2280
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
            Index           =   13
            Left            =   6600
            TabIndex        =   95
            Text            =   "999"
            ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
            Top             =   600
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
            Index           =   14
            Left            =   6600
            TabIndex        =   98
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
            Index           =   12
            Left            =   6000
            TabIndex        =   93
            Text            =   "999"
            ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
            Top             =   120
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
            Left            =   2040
            TabIndex        =   89
            Text            =   "999"
            ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
            Top             =   5280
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
            Index           =   9
            Left            =   2040
            TabIndex        =   87
            Text            =   "999"
            ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
            Top             =   4680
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
            Left            =   2040
            TabIndex        =   91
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
            Index           =   8
            Left            =   2400
            TabIndex        =   85
            Text            =   "999"
            ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
            Top             =   4080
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
            Index           =   3
            Left            =   2760
            TabIndex        =   75
            Text            =   "999"
            ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
            Top             =   1620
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
            Index           =   5
            Left            =   2760
            TabIndex        =   79
            Text            =   "999"
            ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
            Top             =   2700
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
            Index           =   4
            Left            =   2760
            TabIndex        =   77
            Text            =   "999"
            ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
            Top             =   2040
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
            Index           =   6
            Left            =   2760
            TabIndex        =   81
            Text            =   "999"
            ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
            Top             =   3060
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
            Index           =   7
            Left            =   2760
            TabIndex        =   83
            Text            =   "999"
            ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
            Top             =   3540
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
            Index           =   0
            Left            =   2760
            TabIndex        =   69
            Text            =   "999"
            ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
            Top             =   120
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
            Index           =   1
            Left            =   2760
            TabIndex        =   71
            Text            =   "999"
            ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
            Top             =   600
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
            Index           =   2
            Left            =   2760
            TabIndex        =   73
            Text            =   "999"
            ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
            Top             =   1020
            Width           =   375
         End
         Begin MSFlexGridLib.MSFlexGrid flxStammdaten2 
            Height          =   1215
            Index           =   0
            Left            =   5880
            TabIndex        =   106
            Top             =   2880
            Width           =   1455
            _ExtentX        =   2566
            _ExtentY        =   2143
            _Version        =   393216
         End
         Begin VB.Label lblStammdatenZusatz2 
            Caption         =   "AVP laut Taxe XXXX"
            Height          =   375
            Index           =   3
            Left            =   7200
            TabIndex        =   96
            Top             =   600
            Width           =   1575
         End
         Begin VB.Label lblchkStammdaten2 
            Caption         =   "aaa"
            Height          =   255
            Index           =   0
            Left            =   500
            TabIndex        =   166
            Top             =   4440
            Visible         =   0   'False
            Width           =   1335
         End
         Begin VB.Label lblSection2 
            Caption         =   "Label1"
            Height          =   255
            Index           =   0
            Left            =   4440
            TabIndex        =   107
            Top             =   5760
            Width           =   2175
         End
         Begin VB.Label lblStammdatenZusatz2 
            Caption         =   "(Für Erwachsene keine Erstattung)"
            Height          =   375
            Index           =   0
            Left            =   3360
            TabIndex        =   105
            Top             =   3720
            Width           =   1575
         End
         Begin VB.Label lblStammdatenZusatz2 
            Caption         =   "Änderung am: 99.99.9999"
            Height          =   375
            Index           =   1
            Left            =   3360
            TabIndex        =   104
            Top             =   4080
            Width           =   1575
         End
         Begin VB.Label lblStammdatenZusatz2 
            Caption         =   "Änderung am: 99.99.9999"
            Height          =   375
            Index           =   2
            Left            =   3120
            TabIndex        =   103
            Top             =   4680
            Width           =   1575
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
            Left            =   3960
            TabIndex        =   94
            Top             =   600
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
            Left            =   3960
            TabIndex        =   97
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
            Index           =   12
            Left            =   4080
            TabIndex        =   92
            Top             =   120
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
            Left            =   240
            TabIndex        =   88
            Top             =   5280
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
            Left            =   120
            TabIndex        =   86
            Top             =   4680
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
            Left            =   120
            TabIndex        =   90
            Top             =   5760
            Width           =   2520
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
            Left            =   120
            TabIndex        =   84
            Top             =   4080
            Width           =   2520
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
            Left            =   120
            TabIndex        =   74
            Top             =   1560
            Width           =   1935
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
            Left            =   120
            TabIndex        =   78
            Top             =   2640
            Width           =   1935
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
            Left            =   240
            TabIndex        =   76
            Top             =   2160
            Width           =   1455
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
            Left            =   120
            TabIndex        =   80
            Top             =   3000
            Width           =   1935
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
            Left            =   120
            TabIndex        =   82
            Top             =   3480
            Width           =   1335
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
            TabIndex        =   68
            Top             =   120
            Width           =   2295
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
            TabIndex        =   70
            Top             =   600
            Width           =   2295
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
            TabIndex        =   72
            Top             =   960
            Width           =   1815
         End
      End
      Begin VB.PictureBox picStammdatenBack 
         Height          =   8895
         Index           =   2
         Left            =   4680
         ScaleHeight     =   8835
         ScaleWidth      =   8115
         TabIndex        =   108
         Top             =   2160
         Width           =   8175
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
            Index           =   17
            Left            =   2400
            TabIndex        =   145
            Text            =   "999"
            ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
            Top             =   6720
            Width           =   375
         End
         Begin VB.ComboBox cboStammdaten3 
            Height          =   315
            Index           =   1
            Left            =   3240
            Style           =   2  'Dropdown-Liste
            TabIndex        =   141
            Top             =   5280
            Width           =   1935
         End
         Begin VB.ComboBox cboStammdaten3 
            Height          =   315
            Index           =   0
            Left            =   5040
            Style           =   2  'Dropdown-Liste
            TabIndex        =   115
            Top             =   960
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
            Index           =   14
            Left            =   3120
            TabIndex        =   126
            Text            =   "999"
            ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
            Top             =   7200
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
            Left            =   2880
            TabIndex        =   124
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
            Index           =   16
            Left            =   2520
            TabIndex        =   128
            Text            =   "999"
            ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
            Top             =   7920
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
            Left            =   3000
            TabIndex        =   138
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
            Index           =   12
            Left            =   2760
            TabIndex        =   140
            Text            =   "999"
            ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
            Top             =   5280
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
            Left            =   2400
            TabIndex        =   143
            Text            =   "999"
            ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
            Top             =   6120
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
            Left            =   2640
            TabIndex        =   130
            Text            =   "999"
            ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
            Top             =   3360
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
            Left            =   2520
            TabIndex        =   132
            Text            =   "999"
            ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
            Top             =   3720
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
            Left            =   2520
            TabIndex        =   134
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
            Index           =   10
            Left            =   2640
            TabIndex        =   136
            Text            =   "999"
            ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
            Top             =   4440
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
            Left            =   2400
            TabIndex        =   123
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
            Index           =   3
            Left            =   3360
            TabIndex        =   117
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
            Index           =   4
            Left            =   3360
            TabIndex        =   119
            Text            =   "999"
            ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
            Top             =   1920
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
            Left            =   3360
            TabIndex        =   121
            Text            =   "999"
            ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
            Top             =   2400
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
            Left            =   4560
            TabIndex        =   114
            Text            =   "999"
            ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
            Top             =   1020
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
            Left            =   4560
            TabIndex        =   112
            Text            =   "999"
            ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
            Top             =   540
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
            Index           =   0
            Left            =   4560
            TabIndex        =   110
            Text            =   "999"
            ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
            Top             =   180
            Width           =   375
         End
         Begin MSFlexGridLib.MSFlexGrid flxStammdaten3 
            Height          =   1215
            Index           =   1
            Left            =   6240
            TabIndex        =   147
            Top             =   2400
            Width           =   1455
            _ExtentX        =   2566
            _ExtentY        =   2143
            _Version        =   393216
         End
         Begin VB.Label lblStammdaten3 
            Caption         =   "Besorger Vorrat"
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
            Left            =   120
            TabIndex        =   144
            Top             =   6840
            Width           =   2160
         End
         Begin VB.Label lblSection3 
            Caption         =   "Label1"
            Height          =   255
            Index           =   0
            Left            =   5760
            TabIndex        =   146
            Top             =   600
            Width           =   2175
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
            Left            =   240
            TabIndex        =   125
            Top             =   7320
            Width           =   2160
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
            Left            =   0
            TabIndex        =   127
            Top             =   8040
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
            Left            =   600
            TabIndex        =   137
            Top             =   4920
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
            Left            =   360
            TabIndex        =   139
            Top             =   5400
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
            Left            =   120
            TabIndex        =   142
            Top             =   6240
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
            Left            =   240
            TabIndex        =   129
            Top             =   3480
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
            Left            =   120
            TabIndex        =   131
            Top             =   3840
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
            Left            =   120
            TabIndex        =   133
            Top             =   4200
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
            Left            =   240
            TabIndex        =   135
            Top             =   4560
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
            Left            =   240
            TabIndex        =   122
            Top             =   3000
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
            Left            =   120
            TabIndex        =   116
            Top             =   1440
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
            Left            =   480
            TabIndex        =   118
            Top             =   1920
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
            Left            =   480
            TabIndex        =   120
            Top             =   2400
            Width           =   2160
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
            Left            =   120
            TabIndex        =   113
            Top             =   960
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
            Left            =   120
            TabIndex        =   111
            Top             =   480
            Width           =   4095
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
            Left            =   120
            TabIndex        =   109
            Top             =   120
            Width           =   4095
         End
      End
      Begin VB.PictureBox picStammdatenBack 
         Height          =   6615
         Index           =   0
         Left            =   -1440
         ScaleHeight     =   6555
         ScaleWidth      =   8475
         TabIndex        =   3
         Top             =   8520
         Width           =   8535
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
            Left            =   4440
            TabIndex        =   28
            Text            =   "999"
            ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
            Top             =   6120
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
            Left            =   4800
            TabIndex        =   32
            Text            =   "99999"
            ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
            Top             =   5100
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
            Left            =   4560
            TabIndex        =   30
            Text            =   "9999999"
            ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
            Top             =   4560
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
            Index           =   13
            Left            =   4560
            TabIndex        =   34
            Text            =   "999"
            ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
            Top             =   5700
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
            Left            =   6360
            TabIndex        =   24
            Text            =   "999"
            ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
            Top             =   3600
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
            Left            =   3960
            Locked          =   -1  'True
            TabIndex        =   26
            Text            =   "9999999"
            ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
            Top             =   4080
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
            Index           =   7
            Left            =   4440
            TabIndex        =   19
            Text            =   "99999999999999"
            ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
            Top             =   2880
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
            Index           =   8
            Left            =   4440
            Locked          =   -1  'True
            TabIndex        =   21
            Text            =   "9999"
            ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
            Top             =   3240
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
            Index           =   9
            Left            =   4560
            Locked          =   -1  'True
            TabIndex        =   23
            Text            =   "9999999"
            ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
            Top             =   3600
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
            Index           =   0
            Left            =   4320
            TabIndex        =   5
            Text            =   "999"
            ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
            Top             =   0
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
            Left            =   4320
            TabIndex        =   7
            Text            =   "999"
            ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
            Top             =   360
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
            Left            =   4320
            TabIndex        =   9
            Text            =   "999"
            ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
            Top             =   840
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
            Index           =   3
            Left            =   4320
            TabIndex        =   11
            Text            =   "999"
            ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
            Top             =   1200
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
            Left            =   4320
            TabIndex        =   13
            Text            =   "WWWWWW"
            ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
            Top             =   1560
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
            Index           =   5
            Left            =   4320
            TabIndex        =   15
            Text            =   "999"
            ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
            Top             =   2040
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
            Index           =   6
            Left            =   4320
            TabIndex        =   17
            Text            =   "999"
            ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
            Top             =   2400
            Width           =   375
         End
         Begin MSFlexGridLib.MSFlexGrid flxStammdaten 
            Height          =   1215
            Index           =   0
            Left            =   6840
            TabIndex        =   66
            TabStop         =   0   'False
            Top             =   720
            Width           =   1455
            _ExtentX        =   2566
            _ExtentY        =   2143
            _Version        =   393216
         End
         Begin VB.Label lblSection 
            Caption         =   "Label1"
            Height          =   255
            Index           =   0
            Left            =   6120
            TabIndex        =   65
            Top             =   240
            Width           =   2175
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
            Left            =   120
            TabIndex        =   27
            Top             =   6240
            Width           =   2055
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
            Left            =   360
            TabIndex        =   31
            Top             =   5100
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
            Left            =   120
            TabIndex        =   29
            Top             =   4560
            Width           =   4095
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
            Left            =   120
            TabIndex        =   33
            Top             =   5700
            Width           =   4095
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
            Left            =   120
            TabIndex        =   25
            Top             =   4080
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
            Left            =   0
            TabIndex        =   18
            Top             =   2880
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
            Left            =   0
            TabIndex        =   20
            Top             =   3240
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
            Left            =   0
            TabIndex        =   22
            Top             =   3600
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
            Left            =   120
            TabIndex        =   12
            Top             =   1560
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
            TabIndex        =   8
            Top             =   960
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
            TabIndex        =   10
            Top             =   1320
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
            TabIndex        =   6
            Top             =   600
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
            TabIndex        =   4
            Top             =   120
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
            Top             =   2040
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
            TabIndex        =   16
            Top             =   2400
            Width           =   4095
         End
      End
      Begin VB.PictureBox picStammdatenBack 
         Height          =   7335
         Index           =   6
         Left            =   1920
         ScaleHeight     =   7275
         ScaleWidth      =   9435
         TabIndex        =   176
         Top             =   4560
         Width           =   9495
         Begin VB.CheckBox chkStammdaten7 
            Caption         =   "&Gefäß für die magistrale Taxierung"
            Height          =   375
            Index           =   0
            Left            =   360
            TabIndex        =   203
            Top             =   6120
            Width           =   5535
         End
         Begin VB.TextBox txtStammdaten7 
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
            Left            =   2880
            TabIndex        =   202
            Text            =   "999"
            ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
            Top             =   5640
            Width           =   375
         End
         Begin VB.TextBox txtStammdaten7 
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
            Left            =   2880
            TabIndex        =   200
            Text            =   "999"
            ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
            Top             =   5160
            Width           =   375
         End
         Begin VB.TextBox txtStammdaten7 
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
            Left            =   2880
            TabIndex        =   198
            Text            =   "999"
            ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
            Top             =   4800
            Width           =   375
         End
         Begin VB.TextBox txtStammdaten7 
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
            Left            =   2880
            TabIndex        =   196
            Text            =   "999"
            ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
            Top             =   4440
            Width           =   375
         End
         Begin VB.TextBox txtStammdaten7 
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
            Left            =   2880
            TabIndex        =   194
            Text            =   "999"
            ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
            Top             =   4020
            Width           =   375
         End
         Begin VB.ComboBox cboStammdaten7 
            Height          =   315
            Index           =   0
            Left            =   3360
            Style           =   2  'Dropdown-Liste
            TabIndex        =   192
            Top             =   3480
            Width           =   1935
         End
         Begin VB.TextBox txtStammdaten7 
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
            Left            =   2880
            TabIndex        =   184
            Text            =   "999"
            ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
            Top             =   1440
            Width           =   375
         End
         Begin VB.TextBox txtStammdaten7 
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
            Left            =   2880
            TabIndex        =   191
            Text            =   "999"
            ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
            Top             =   3420
            Width           =   375
         End
         Begin VB.TextBox txtStammdaten7 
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
            Left            =   2880
            TabIndex        =   188
            Text            =   "999"
            ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
            Top             =   2460
            Width           =   375
         End
         Begin VB.TextBox txtStammdaten7 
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
            Left            =   2880
            TabIndex        =   186
            Text            =   "999"
            ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
            Top             =   1860
            Width           =   375
         End
         Begin VB.TextBox txtStammdaten7 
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
            TabIndex        =   178
            Text            =   "999"
            ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
            Top             =   120
            Width           =   375
         End
         Begin VB.TextBox txtStammdaten7 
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
            TabIndex        =   180
            Text            =   "999"
            ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
            Top             =   600
            Width           =   375
         End
         Begin VB.TextBox txtStammdaten7 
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
            Left            =   2880
            TabIndex        =   182
            Text            =   "999"
            ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
            Top             =   1020
            Width           =   375
         End
         Begin VB.TextBox txtStammdaten7 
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
            Left            =   8040
            TabIndex        =   231
            Text            =   "999"
            ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
            Top             =   6240
            Width           =   375
         End
         Begin VB.TextBox txtStammdaten7 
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
            Left            =   8040
            TabIndex        =   229
            Text            =   "999"
            ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
            Top             =   5760
            Width           =   375
         End
         Begin VB.TextBox txtStammdaten7 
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
            Left            =   8040
            TabIndex        =   227
            Text            =   "999"
            ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
            Top             =   5280
            Width           =   375
         End
         Begin VB.TextBox txtStammdaten7 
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
            Left            =   8160
            TabIndex        =   225
            Text            =   "999"
            ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
            Top             =   4800
            Width           =   375
         End
         Begin VB.TextBox txtStammdaten7 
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
            Left            =   8160
            TabIndex        =   223
            Text            =   "999"
            ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
            Top             =   4320
            Width           =   375
         End
         Begin VB.TextBox txtStammdaten7 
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
            Left            =   8160
            TabIndex        =   221
            Text            =   "999"
            ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
            Top             =   3840
            Width           =   375
         End
         Begin VB.TextBox txtStammdaten7 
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
            Left            =   8160
            TabIndex        =   219
            Text            =   "999"
            ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
            Top             =   3360
            Width           =   375
         End
         Begin VB.TextBox txtStammdaten7 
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
            Left            =   8160
            TabIndex        =   217
            Text            =   "999"
            ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
            Top             =   3000
            Width           =   375
         End
         Begin VB.TextBox txtStammdaten7 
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
            Left            =   8040
            TabIndex        =   215
            Text            =   "999"
            ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
            Top             =   2520
            Width           =   375
         End
         Begin VB.TextBox txtStammdaten7 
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
            Left            =   8040
            TabIndex        =   213
            Text            =   "999"
            ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
            Top             =   2040
            Width           =   375
         End
         Begin VB.TextBox txtStammdaten7 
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
            Left            =   8040
            TabIndex        =   211
            Text            =   "999"
            ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
            Top             =   1560
            Width           =   375
         End
         Begin VB.TextBox txtStammdaten7 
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
            Left            =   8040
            TabIndex        =   209
            Text            =   "999"
            ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
            Top             =   1080
            Width           =   375
         End
         Begin VB.TextBox txtStammdaten7 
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
            Left            =   8160
            TabIndex        =   207
            Text            =   "999"
            ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
            Top             =   600
            Width           =   375
         End
         Begin VB.TextBox txtStammdaten7 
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
            Left            =   8040
            TabIndex        =   205
            Text            =   "999"
            ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
            Top             =   120
            Width           =   375
         End
         Begin VB.Label lblchkStammdaten7 
            Caption         =   "aaa"
            Height          =   255
            Index           =   0
            Left            =   720
            TabIndex        =   234
            Top             =   6480
            Visible         =   0   'False
            Width           =   1335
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
            Left            =   120
            TabIndex        =   201
            Top             =   5520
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
            Left            =   120
            TabIndex        =   199
            Top             =   5040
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
            Left            =   120
            TabIndex        =   197
            Top             =   4680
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
            Left            =   120
            TabIndex        =   195
            Top             =   4320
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
            Left            =   120
            TabIndex        =   193
            Top             =   3960
            Width           =   1215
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
            Left            =   240
            TabIndex        =   183
            Top             =   1440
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
            Left            =   120
            TabIndex        =   190
            Top             =   3360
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
            Left            =   120
            TabIndex        =   187
            Top             =   2400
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
            Left            =   120
            TabIndex        =   185
            Top             =   1800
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
            Left            =   120
            TabIndex        =   177
            Top             =   120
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
            Left            =   120
            TabIndex        =   179
            Top             =   600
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
            Left            =   120
            TabIndex        =   181
            Top             =   960
            Width           =   1455
         End
         Begin VB.Label lblStammdatenZusatz7 
            Caption         =   "(Für Erwachsene keine Erstattung)"
            Height          =   375
            Index           =   0
            Left            =   3360
            TabIndex        =   189
            Top             =   2400
            Width           =   2415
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
            Left            =   5400
            TabIndex        =   230
            Top             =   6240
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
            Left            =   5400
            TabIndex        =   228
            Top             =   5760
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
            Left            =   5400
            TabIndex        =   226
            Top             =   5280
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
            Left            =   5520
            TabIndex        =   224
            Top             =   4800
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
            Left            =   5520
            TabIndex        =   222
            Top             =   4320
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
            Left            =   5520
            TabIndex        =   220
            Top             =   3840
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
            Left            =   5520
            TabIndex        =   218
            Top             =   3360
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
            Left            =   5520
            TabIndex        =   216
            Top             =   3000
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
            Left            =   5400
            TabIndex        =   214
            Top             =   2520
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
            Left            =   5400
            TabIndex        =   212
            Top             =   2040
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
            Left            =   5400
            TabIndex        =   210
            Top             =   1560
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
            Left            =   5400
            TabIndex        =   208
            Top             =   1080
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
            Left            =   5520
            TabIndex        =   206
            Top             =   600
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
            Left            =   5400
            TabIndex        =   204
            Top             =   120
            Width           =   2295
         End
         Begin VB.Label lblSection7 
            Caption         =   "Label1"
            Height          =   255
            Index           =   0
            Left            =   1320
            TabIndex        =   232
            Top             =   480
            Width           =   2175
         End
      End
      Begin VB.PictureBox picStammdatenBack 
         Height          =   2535
         Index           =   3
         Left            =   720
         ScaleHeight     =   2475
         ScaleWidth      =   6195
         TabIndex        =   148
         Top             =   5040
         Width           =   6255
         Begin MSFlexGridLib.MSFlexGrid flxStammdaten4 
            Height          =   1215
            Index           =   0
            Left            =   120
            TabIndex        =   150
            Top             =   720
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
            Left            =   2160
            TabIndex        =   152
            Top             =   720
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
            Left            =   4200
            TabIndex        =   154
            Top             =   720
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
            Index           =   2
            Left            =   4200
            TabIndex        =   153
            Top             =   120
            Width           =   2175
         End
         Begin VB.Label lblSection4 
            Caption         =   "Label1"
            Height          =   255
            Index           =   1
            Left            =   2160
            TabIndex        =   151
            Top             =   120
            Width           =   2175
         End
         Begin VB.Label lblSection4 
            Caption         =   "Label1"
            Height          =   255
            Index           =   0
            Left            =   120
            TabIndex        =   149
            Top             =   120
            Width           =   2175
         End
      End
      Begin VB.PictureBox picStammdatenBack 
         Height          =   3735
         Index           =   5
         Left            =   3600
         ScaleHeight     =   3675
         ScaleWidth      =   5235
         TabIndex        =   167
         Top             =   4080
         Width           =   5295
         Begin nlCommandButton.nlCommand nlcmdF8 
            Height          =   375
            Left            =   3480
            TabIndex        =   233
            Top             =   1800
            Width           =   1335
            _ExtentX        =   2355
            _ExtentY        =   661
            Caption         =   "nlCommand"
         End
         Begin VB.CommandButton cmdF8 
            Caption         =   "&Einzeln"
            Height          =   450
            Left            =   3480
            TabIndex        =   170
            Top             =   1080
            Width           =   1200
         End
         Begin MSFlexGridLib.MSFlexGrid flxStammdaten6 
            Height          =   1215
            Index           =   0
            Left            =   960
            TabIndex        =   169
            Top             =   480
            Width           =   1455
            _ExtentX        =   2566
            _ExtentY        =   2143
            _Version        =   393216
         End
         Begin MSFlexGridLib.MSFlexGrid flxStammdaten6 
            Height          =   1215
            Index           =   1
            Left            =   960
            TabIndex        =   172
            Top             =   2040
            Width           =   1455
            _ExtentX        =   2566
            _ExtentY        =   2143
            _Version        =   393216
            WordWrap        =   -1  'True
         End
         Begin VB.Label lblSection6 
            Caption         =   "Label1"
            Height          =   255
            Index           =   1
            Left            =   240
            TabIndex        =   171
            Top             =   1920
            Width           =   2175
         End
         Begin VB.Label lblSection6 
            Caption         =   "Label1"
            Height          =   255
            Index           =   0
            Left            =   360
            TabIndex        =   168
            Top             =   240
            Width           =   2175
         End
      End
      Begin VB.PictureBox picStammdatenBack 
         Height          =   3375
         Index           =   4
         Left            =   -120
         ScaleHeight     =   3315
         ScaleWidth      =   4635
         TabIndex        =   155
         Top             =   2640
         Width           =   4695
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
            Left            =   2640
            TabIndex        =   157
            Text            =   "999"
            ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
            Top             =   600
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
            Index           =   1
            Left            =   2640
            TabIndex        =   159
            Text            =   "999"
            ToolTipText     =   "Obergrenze, bis zu der eine Liste automatisch aufgeblendet wird"
            Top             =   1080
            Width           =   375
         End
         Begin MSFlexGridLib.MSFlexGrid flxStammdaten5 
            Height          =   1215
            Index           =   0
            Left            =   360
            TabIndex        =   160
            Top             =   1800
            Width           =   3975
            _ExtentX        =   7011
            _ExtentY        =   2143
            _Version        =   393216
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
            Left            =   120
            TabIndex        =   156
            Top             =   720
            Width           =   1695
         End
         Begin VB.Label lblSection5 
            Caption         =   "Label1"
            Height          =   255
            Index           =   0
            Left            =   120
            TabIndex        =   161
            Top             =   120
            Width           =   2175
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
            Left            =   0
            TabIndex        =   158
            Top             =   1200
            Width           =   1695
         End
      End
      Begin TabDlg.SSTab tabStammdaten 
         Height          =   645
         Left            =   -120
         TabIndex        =   35
         Top             =   840
         Width           =   12060
         _ExtentX        =   21273
         _ExtentY        =   1138
         _Version        =   393216
         Style           =   1
         Tabs            =   8
         Tab             =   1
         TabsPerRow      =   8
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
         TabPicture(0)   =   "nlArtStamm.frx":014A
         Tab(0).ControlEnabled=   0   'False
         Tab(0).ControlCount=   0
         TabCaption(1)   =   "&2 - Preise"
         TabPicture(1)   =   "nlArtStamm.frx":0166
         Tab(1).ControlEnabled=   -1  'True
         Tab(1).ControlCount=   0
         TabCaption(2)   =   "&3 - Lagerdaten"
         TabPicture(2)   =   "nlArtStamm.frx":0182
         Tab(2).ControlEnabled=   0   'False
         Tab(2).ControlCount=   0
         TabCaption(3)   =   "&4 - Abgabedaten"
         TabPicture(3)   =   "nlArtStamm.frx":019E
         Tab(3).ControlEnabled=   0   'False
         Tab(3).ControlCount=   0
         TabCaption(4)   =   "&5 - PhCare"
         TabPicture(4)   =   "nlArtStamm.frx":01BA
         Tab(4).ControlEnabled=   0   'False
         Tab(4).ControlCount=   0
         TabCaption(5)   =   "&6 - Vorrat"
         TabPicture(5)   =   "nlArtStamm.frx":01D6
         Tab(5).ControlEnabled=   0   'False
         Tab(5).ControlCount=   0
         TabCaption(6)   =   "&7 - Hilfstaxe"
         TabPicture(6)   =   "nlArtStamm.frx":01F2
         Tab(6).ControlEnabled=   0   'False
         Tab(6).ControlCount=   0
         TabCaption(7)   =   "&8 - Verfalldaten"
         TabPicture(7)   =   "nlArtStamm.frx":020E
         Tab(7).ControlEnabled=   0   'False
         Tab(7).ControlCount=   0
      End
      Begin VB.PictureBox picStammdatenBackLeer 
         Height          =   2055
         Left            =   6480
         ScaleHeight     =   1995
         ScaleWidth      =   3195
         TabIndex        =   173
         Top             =   7560
         Width           =   3255
      End
      Begin VB.PictureBox picTab 
         AutoRedraw      =   -1  'True
         BorderStyle     =   0  'Kein
         Height          =   735
         Index           =   0
         Left            =   4800
         ScaleHeight     =   735
         ScaleWidth      =   2055
         TabIndex        =   165
         Top             =   5400
         Width           =   2055
      End
      Begin VB.PictureBox picStammdatenBack 
         Height          =   2055
         Index           =   7
         Left            =   7080
         ScaleHeight     =   1995
         ScaleWidth      =   3195
         TabIndex        =   164
         Top             =   3840
         Width           =   3255
         Begin MSFlexGridLib.MSFlexGrid flxStammdaten8 
            Height          =   1215
            Index           =   0
            Left            =   1080
            TabIndex        =   163
            Top             =   480
            Width           =   1455
            _ExtentX        =   2566
            _ExtentY        =   2143
            _Version        =   393216
         End
         Begin VB.Label lblSection8 
            Caption         =   "Label1"
            Height          =   255
            Index           =   0
            Left            =   120
            TabIndex        =   162
            Top             =   120
            Width           =   2175
         End
      End
      Begin VB.TextBox txtHeader 
         Height          =   375
         Index           =   0
         Left            =   0
         TabIndex        =   52
         Top             =   0
         Width           =   1095
      End
      Begin VB.TextBox txtHeader 
         Height          =   375
         Index           =   1
         Left            =   1200
         TabIndex        =   53
         Top             =   0
         Width           =   1095
      End
      Begin VB.TextBox txtHeader 
         Height          =   375
         Index           =   2
         Left            =   2520
         TabIndex        =   54
         Top             =   0
         Width           =   855
      End
      Begin VB.TextBox txtHeader 
         Height          =   375
         Index           =   3
         Left            =   3600
         TabIndex        =   55
         Top             =   0
         Width           =   615
      End
      Begin VB.TextBox txtAuswahl 
         Height          =   375
         Index           =   0
         Left            =   9960
         TabIndex        =   2
         Top             =   6960
         Width           =   1575
      End
      Begin VB.CommandButton cmdOk 
         Caption         =   "OK"
         Default         =   -1  'True
         Height          =   450
         Index           =   0
         Left            =   10320
         TabIndex        =   37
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
         TabIndex        =   38
         TabStop         =   0   'False
         Top             =   5280
         Width           =   1200
      End
      Begin MSFlexGridLib.MSFlexGrid flxInfo 
         Height          =   540
         Index           =   0
         Left            =   9720
         TabIndex        =   36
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
         TabIndex        =   47
         Tag             =   "0"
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
      Begin MSFlexGridLib.MSFlexGrid flxInfoZusatz 
         Height          =   420
         Index           =   0
         Left            =   8640
         TabIndex        =   175
         TabStop         =   0   'False
         Top             =   2040
         Width           =   2640
         _ExtentX        =   4657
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
         TabIndex        =   58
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
         TabIndex        =   57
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
         TabIndex        =   48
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
         TabIndex        =   1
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
         TabIndex        =   41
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
         TabIndex        =   40
         Top             =   270
         Width           =   1935
      End
   End
   Begin MSFlexGridLib.MSFlexGrid flxDruckSort 
      Height          =   735
      Left            =   0
      TabIndex        =   59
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
      TabIndex        =   61
      Top             =   0
      Visible         =   0   'False
      Width           =   1215
      _ExtentX        =   2143
      _ExtentY        =   661
      _Version        =   393216
   End
   Begin MSFlexGridLib.MSFlexGrid flxAltePreise 
      Height          =   375
      Left            =   0
      TabIndex        =   235
      Top             =   0
      Visible         =   0   'False
      Width           =   1215
      _ExtentX        =   2143
      _ExtentY        =   661
      _Version        =   393216
      Cols            =   3
   End
   Begin ComctlLib.ImageList imgToolbar 
      Index           =   3
      Left            =   17640
      Top             =   1080
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      MaskColor       =   12632256
      _Version        =   327682
   End
   Begin ComctlLib.ImageList imgToolbar 
      Index           =   4
      Left            =   17640
      Top             =   1680
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      MaskColor       =   12632256
      _Version        =   327682
   End
   Begin ComctlLib.ImageList imgToolbar 
      Index           =   2
      Left            =   17640
      Top             =   480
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
            Picture         =   "nlArtStamm.frx":022A
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "nlArtStamm.frx":033C
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "nlArtStamm.frx":05CE
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "nlArtStamm.frx":06E0
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "nlArtStamm.frx":07F2
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "nlArtStamm.frx":0A84
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "nlArtStamm.frx":0D16
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "nlArtStamm.frx":1030
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "nlArtStamm.frx":134A
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "nlArtStamm.frx":1664
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "nlArtStamm.frx":197E
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "nlArtStamm.frx":1C98
            Key             =   ""
         EndProperty
         BeginProperty ListImage13 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "nlArtStamm.frx":1FB2
            Key             =   ""
         EndProperty
         BeginProperty ListImage14 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "nlArtStamm.frx":2244
            Key             =   ""
         EndProperty
         BeginProperty ListImage15 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "nlArtStamm.frx":255E
            Key             =   ""
         EndProperty
         BeginProperty ListImage16 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "nlArtStamm.frx":2878
            Key             =   ""
         EndProperty
         BeginProperty ListImage17 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "nlArtStamm.frx":2B92
            Key             =   ""
         EndProperty
         BeginProperty ListImage18 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "nlArtStamm.frx":2EAC
            Key             =   ""
         EndProperty
         BeginProperty ListImage19 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "nlArtStamm.frx":2FBE
            Key             =   ""
         EndProperty
         BeginProperty ListImage20 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "nlArtStamm.frx":3250
            Key             =   ""
         EndProperty
         BeginProperty ListImage21 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "nlArtStamm.frx":3362
            Key             =   ""
         EndProperty
         BeginProperty ListImage22 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "nlArtStamm.frx":35F4
            Key             =   ""
         EndProperty
         BeginProperty ListImage23 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "nlArtStamm.frx":390E
            Key             =   ""
         EndProperty
         BeginProperty ListImage24 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "nlArtStamm.frx":3C28
            Key             =   ""
         EndProperty
         BeginProperty ListImage25 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "nlArtStamm.frx":3F42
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
            Picture         =   "nlArtStamm.frx":425C
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "nlArtStamm.frx":44EE
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "nlArtStamm.frx":4808
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "nlArtStamm.frx":4B22
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "nlArtStamm.frx":4C34
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "nlArtStamm.frx":4EC6
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "nlArtStamm.frx":51E0
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "nlArtStamm.frx":54FA
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "nlArtStamm.frx":5814
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "nlArtStamm.frx":5B2E
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "nlArtStamm.frx":5E48
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "nlArtStamm.frx":6162
            Key             =   ""
         EndProperty
         BeginProperty ListImage13 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "nlArtStamm.frx":647C
            Key             =   ""
         EndProperty
         BeginProperty ListImage14 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "nlArtStamm.frx":670E
            Key             =   ""
         EndProperty
         BeginProperty ListImage15 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "nlArtStamm.frx":6A28
            Key             =   ""
         EndProperty
         BeginProperty ListImage16 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "nlArtStamm.frx":6D42
            Key             =   ""
         EndProperty
         BeginProperty ListImage17 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "nlArtStamm.frx":705C
            Key             =   ""
         EndProperty
         BeginProperty ListImage18 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "nlArtStamm.frx":7376
            Key             =   ""
         EndProperty
         BeginProperty ListImage19 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "nlArtStamm.frx":7608
            Key             =   ""
         EndProperty
         BeginProperty ListImage20 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "nlArtStamm.frx":789A
            Key             =   ""
         EndProperty
         BeginProperty ListImage21 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "nlArtStamm.frx":7B2C
            Key             =   ""
         EndProperty
         BeginProperty ListImage22 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "nlArtStamm.frx":7DBE
            Key             =   ""
         EndProperty
         BeginProperty ListImage23 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "nlArtStamm.frx":80D8
            Key             =   ""
         EndProperty
         BeginProperty ListImage24 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "nlArtStamm.frx":83F2
            Key             =   ""
         EndProperty
         BeginProperty ListImage25 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "nlArtStamm.frx":870C
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin VB.Menu mnuDatei 
      Caption         =   "&Datei"
      Begin VB.Menu mnuDateiInd 
         Caption         =   "&Artikelstammdaten"
         Index           =   0
      End
      Begin VB.Menu mnuDateiInd 
         Caption         =   "&Hilfstaxe"
         Index           =   1
      End
      Begin VB.Menu mnuDateiInd 
         Caption         =   "&Merkzettel (Besorger)"
         Index           =   2
      End
      Begin VB.Menu mnuDateiInd 
         Caption         =   "&Sonderpreispflege"
         Index           =   3
      End
      Begin VB.Menu mnuDateiInd 
         Caption         =   "Bestells&perren (Datum)"
         Index           =   4
      End
      Begin VB.Menu mnuDummy21 
         Caption         =   "-"
      End
      Begin VB.Menu mnuDrucken 
         Caption         =   "&Drucken"
         Begin VB.Menu mnuDruckenInd 
            Caption         =   "&Artikellisten"
            Index           =   0
         End
         Begin VB.Menu mnuDruckenInd 
            Caption         =   "&Verfalldatenkontrolle"
            Index           =   1
         End
         Begin VB.Menu mnuDruckenInd 
            Caption         =   "&Merkzettel"
            Index           =   2
         End
         Begin VB.Menu mnuDruckenInd 
            Caption         =   "&Teurer/Billiger werdende Artikel"
            Index           =   3
         End
         Begin VB.Menu mnuDruckenInd 
            Caption         =   "Neue NICHT-lagernde &Rabattartikel"
            Index           =   4
         End
         Begin VB.Menu mnuDruckenInd 
            Caption         =   "&Infotexte"
            Index           =   5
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
         Caption         =   "Permanente &Inventur"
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
         Begin VB.Menu mnuReorgInd 
            Caption         =   "&Verfalldaten"
            Index           =   6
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
      Begin VB.Menu mnuDummy9 
         Caption         =   "-"
      End
      Begin VB.Menu mnuMdb2Sql 
         Caption         =   "&Lagerbewegungen zu SQL konvertieren "
         Index           =   0
      End
      Begin VB.Menu mnuMdb2Sql 
         Caption         =   "&Absagen zu SQL konvertieren "
         Index           =   1
      End
   End
   Begin VB.Menu mnuSecurPharm 
      Caption         =   "SecurPharm"
      Begin VB.Menu mnuSecurPharmAktiv 
         Caption         =   "Aktiv"
      End
      Begin VB.Menu mnuDummy22 
         Caption         =   "-"
      End
      Begin VB.Menu mnuPackungen 
         Caption         =   "&Packungen"
         Shortcut        =   +^{F4}
      End
   End
End
Attribute VB_Name = "frmnlArtStamm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Const INI_SECTION = "ArtikelStamm"
Const INFO_SECTION = "Infobereich ArtikelStamm"
Const ARBEIT_SECTION = "Arbeitsbereich ArtikelStamm"

Const PROF_DB = "PROFILE.MDB"

Const PI = 3.14159265358979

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
Dim VerfallEditAktiv%
'Dim MerkzettelAktiv%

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
Dim NnEkTypen$(9)

Dim EditObj As Object

Dim OrgAep#
Dim OrgFap#
Dim OrgPk%

Dim LastTxt$

Dim MerkzettelBookmarks() As Variant

Dim PopupButtonWidth%, PopupButtonHeight%
Dim PopupStartX%, PopupStartY%
Dim ActPopupInd%

Private Type PopupEntry
    Caption As String * 50
    Enabled As Integer
    AddY As Integer
    TopY As Integer
End Type
Dim PopupButtons(12) As PopupEntry
Dim AnzPopupButtons%
Dim PopUpErg%
Dim InButton%

Dim TabNamen$(8)
Dim TabEnabled%(8)
Dim AktTab%

Dim yDiff%

Private Const DefErrModul = "nlArtStamm.FRM"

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
        mnuBearbeitenInd(MENU_F3).Enabled = False   'True
        mnuBearbeitenInd(MENU_F4).Enabled = False   'True
        mnuBearbeitenInd(MENU_F5).Enabled = True
        mnuBearbeitenInd(MENU_F6).Enabled = True 'false
        mnuBearbeitenInd(MENU_F7).Enabled = True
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
Call opToolbar.ShowToolbar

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
        If (MessageBox("AVP neu kalkulieren?", vbQuestion Or vbYesNo Or vbDefaultButton1) = vbYes) Then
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

Private Sub chkStammdaten7_Click(index As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("chkStammdaten7_Click")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
Select Case DefErrAnswer(Err.Source, Err.Number, Err.Description, DefErrModul)
Case vbRetry
  Resume
Case vbIgnore
  Resume Next
End Select
End
DefErrEnd:
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!

If (chkStammdaten7(0).Enabled) Then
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
ElseIf (index = 3) Then
    frmSonderPr.Show 1
Else
    frmBestellSperren.Show 1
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

flxAltePreise.Visible = False

If (ProgrammModus% = 1) Then
ElseIf (ActiveControl.Name = picPopUp.Name) Then
    picPopUp.Visible = False
ElseIf (ActiveControl.Name = flxQuittieren.Name) Then
    flxQuittieren.Visible = False
ElseIf (ActiveControl.Name = flxAltePreise.Name) Then
    flxAltePreise.Visible = False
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
ElseIf (ActiveControl.Name = picPopUp.Name) Then
    PopUpErg = ActPopupInd
    picPopUp.Visible = False
ElseIf (ActiveControl.Name = cmdOk(0).Name) Then
    If (LagerCheck) Then
        Call StammdatenSpeichern
        EditErg% = True
        Unload Me
    End If
ElseIf (ActiveControl.Name = flxQuittieren.Name) Then
    Call flxQuittieren_DblClick
ElseIf (ActiveControl.Name = txtAuswahl(0).Name) Then
        txt$ = Trim(txtAuswahl(0).text)
        
        LastTxt$ = txt$
        
        If (Len(txt) > 15) Then
            txt = CheckSecurPharm(txt)
            If (InStr(para.Benutz, "S") > 0) And (SecurPharmValue(0) <> "") And (SecurPharmValue(2) <> "") Then
'                Dim sHochladedatum$, sVeribeginn_Pflicht$
'                Dim iVerfallMonate As Integer
                Dim bAbgabefähig As Boolean
'
'                bAbgabefähig = True
'
'                SQLStr$ = "SELECT * FROM TAXE WHERE PZN = " + SqlPzn(txt)
'                'Set TaxeRec = TaxeDB.OpenRecordset(SQLStr$)
'                On Error Resume Next
'                TaxeRec.Close
'                Err.Clear
'                On Error GoTo DefErr
'                TaxeRec.Open SQLStr, taxeAdoDB.ActiveConn
'                If (TaxeRec.EOF = False) Then
'                    sHochladedatum = Trim(CheckNullStr(TaxeRec!Hochladedatum))
'
'                    sVeribeginn_Pflicht = Trim(CheckNullStr(TaxeRec!Veribeginn_Pflicht))
'                    If (Len(sVeribeginn_Pflicht) = 6) Then
'                        sVeribeginn_Pflicht = Mid(sVeribeginn_Pflicht, 3) + Left(sVeribeginn_Pflicht, 2) + "01"
'                    Else
'                        sVeribeginn_Pflicht = ""
'                    End If
'
'                    iVerfallMonate = CheckNullInt(TaxeRec!VerfallMonate)
'                    If (sHochladedatum <> "") Then
'                        If (Format(Now, "YYYYMMDD") >= sHochladedatum) Then
'                            If (SecurPharmValue(0) = "") Then   'kein DMC eingelesen
'                                If (sVeribeginn_Pflicht <> "") Then
'                                    If (Format(Now, "YYYYMMDD") >= sVeribeginn_Pflicht) Then
'                                        bAbgabefähig = False
'                                    End If
'                                End If
'                            Else
'                                If (sVeribeginn_Pflicht = "") Then
'                                    If (iVerfallMonate > 0) Then
'                                        Dim dtDV As Date
'                                        dtDV = CDate("09.02.2019")
'                                        dtDV = DateAdd("m", iVerfallMonate, dtDV)
'                                        sVeribeginn_Pflicht = Format(dtDV, "YYYYMMDD")
'                                    Else
'                                        sVeribeginn_Pflicht = "20991231"
'                                    End If
'                                End If
'                                If (sVeribeginn_Pflicht < "20" + SecurPharmValue(3)) Then
'                                    Dim bErg As Boolean
'                                    bAbgabefähig = SecurPharmAufruf(1, SecurPharmValue(0), SecurPharmValue(2))
'                                End If
'                            End If
'                        End If
'                    End If
'                End If
                
                bAbgabefähig = SecurPharmAufruf(1, SecurPharmValue(0), SecurPharmValue(2), SecurPharmValue(3))

                
                Dim sSec As String
                sSec = ""
                For i = 0 To 3
                    sSec = sSec + SecurPharmField(i) + ":  " + SecurPharmValue(i) + vbCrLf
                Next i
                sSec = sSec + vbCrLf
                
                If (bAbgabefähig = False) Then
                    Call MsgBox(sSec + "Achtung: Packung NICHT abgabefähig!", vbCritical)
'                Else
 '                   Call MsgBox(sSec + "Packung abgabefähig!", vbInformation)
                End If
                
                
            End If
        End If
        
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
            sErg = "1"
            pzn = "0010808"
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
ElseIf (ActiveControl.Name = flxStammdaten8(0).Name) Then
    Set EditObj = flxStammdaten8(ActiveControl.index)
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
        MySendKeys "{TAB}", True
    Else
        txt$ = h$
        sErg$ = Matchcode(0, pzn$, txt$, True, True, True)
        If (sErg$ <> "") Then
            txtStammdaten(12).text = pzn$
            SQLStr$ = "SELECT * FROM TAXE WHERE PZN = " + SqlPzn(pzn$)
            'Set TaxeRec = TaxeDB.OpenRecordset(SQLStr$)
            On Error Resume Next
            TaxeRec.Close
            Err.Clear
            On Error GoTo DefErr
            TaxeRec.Open SQLStr, taxeAdoDB.ActiveConn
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

Private Sub cmdF8_Click()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("cmdF8_Click")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
Select Case DefErrAnswer(Err.Source, Err.Number, Err.Description, DefErrModul)
Case vbRetry
  Resume
Case vbIgnore
  Resume Next
End Select
End
DefErrEnd:
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Dim i%, col%

With flxStammdaten6(0)
    .FillStyle = flexFillRepeat
        
    col% = 2
    
    .row = 1
    .col = 1
    .RowSel = .Rows - 1
    .ColSel = .col
    .CellBackColor = .BackColor
    
    cmdF8.Enabled = False
    nlcmdF8.Enabled = False

    .row = 1
    .col = col%
    .RowSel = .Rows - 1
    .ColSel = .Cols - 1
    .CellBackColor = vbWhite
    
    .FillStyle = flexFillSingle
    
    .row = .FixedRows
    .col = col%
    .ColSel = .col
    
    .SetFocus
End With

Call DefErrPop
End Sub

Private Sub flxStammdaten6_RowColChange(index As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("flxStammdaten6_RowColChange")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
Select Case DefErrAnswer(Err.Source, Err.Number, Err.Description, DefErrModul)
Case vbRetry
  Resume
Case vbIgnore
  Resume Next
End Select
End
DefErrEnd:
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!

With flxStammdaten6(index)
    If (index = 0) And (.Visible) Then
        If (para.Newline) And (nlcmdF8.Enabled) Then
            .col = 1
        ElseIf (para.Newline = 0) And (cmdF8.Enabled) Then
            .col = 1
        ElseIf (.col < 2) Then
            .col = 2
        End If
    End If
End With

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

If ((Shift And vbShiftMask) = 0) And ((Shift And vbAltMask) = 0) And (KeyCode = vbKeyF1) Then
    Call ShowPopupMenu(0)
End If

'If ((Shift And vbCtrlMask) <> 0) And ((Shift And vbAltMask) <> 0) And (KeyCode = vbKeyF1) Then
'    Call SqlBackup
'End If
'If ((Shift And vbCtrlMask) <> 0) And ((Shift And vbAltMask) <> 0) And (KeyCode = vbKeyF2) Then
'    Call SqlRestore
'End If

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

If (Shift And vbAltMask) And (KeyCode >= 49) And (KeyCode <= 57) Then
    Call picTab_Click(KeyCode - 49)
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

Set frmAction = Me

INI_DATEI = CurDir + "\winop.ini"
   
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
'Call opToolbar.InitToolbar(Me, INI_DATEI, INI_SECTION, h$)
If (para.Newline) Then
    Call opToolbar.InitToolbar(Me, App.EXEName, INI_SECTION, h)
Else
    Call opToolbar.InitToolbar(Me, INI_DATEI, INI_SECTION, h)
End If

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
lblHeaderWert(1).Caption = String(70, "X")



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
NnEkTypen$(9) = "25 GH-Angebot, manuelle Eingabe"
 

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

mnuMdb2Sql(0).Enabled = (sqlop.IstSqlServerDB("Lagerbewegungen" + sqlop.SqlGetSuffix) = 0)
mnuMdb2Sql(1).Enabled = (sqlop.IstSqlServerDB("Absagen" + sqlop.SqlGetSuffix) = 0)
    
If (para.Newline) Then
    mnuToolbar.Visible = False
    mnuNlToolbar.Visible = True
    mnuNlToolbarInd(opToolbar.Size).Checked = True
End If

ProgrammModus% = 0

flxarbeit(0).Visible = False
flxInfo(0).Visible = True

'mnuBearbeitenLayout.Enabled = False

'mnuZusatzInfo.Enabled = False

mnuCave.Enabled = CaveOk%

mnuReorgInd(6).Enabled = VerfallDbOk

        
mnuDruckenInd(3).Enabled = False
If (para.Land = "D") Then
    TaxeDir$ = para.TaxeLw + ":\taxe"
    VorabTaxeDir$ = TaxeDir$ + "\NEUTAXE"

    h$ = VorabTaxeDir$ + "\teurer.txt"
    If (Dir(h$) = "") Then
        h$ = TaxeDir$ + "\teurer.txt"
    End If
    mnuDruckenInd(3).Enabled = (Dir(h$) <> "")
End If
        
mnuBearbeitenZusatzInd(0).Caption = "Artikeldaten &übernehmen"
mnuBearbeitenZusatzInd(0).Enabled = False
    
Load mnuBearbeitenZusatzInd(1)
mnuBearbeitenZusatzInd(1).Caption = "&PZN übertragen"
mnuBearbeitenZusatzInd(1).Enabled = True

'Load mnuBearbeitenZusatz(1)
'mnuBearbeitenZusatz(1).Caption = "Alle Artikel ab &BM " + Trim(frmActiondaten.txtStammdaten3(0).Text) + " zuordnen"
'mnuBearbeitenZusatz(1).Enabled = True

mnuIntegritaet.Enabled = False
For i = 0 To 5
    mnuReorgInd(i).Enabled = False
Next i

h$ = "1"
l& = GetPrivateProfileString("Allgemein", "Aktiv", "1", h$, 2, CurDir + "\SecurPh.ini")
h$ = Left$(h$, l&)
mnuSecurPharmAktiv.Caption = IIf(h = "1", "Aktiv", "INAKTIV")


HochfahrenAktiv% = False
picBack(0).Visible = True

'tmrStart.Enabled = False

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
Dim i%, X%, y%, yDiff%, TxtHe%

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
        .Top = lblAnzahlWert(i% - 1).Top + TxtHe
    End With
Next i%

With lblAnzahl(0)
    .Left = lblAnzahlWert(0).Left - .Width - 150
    If (para.MARS) Then
        .Left = .Left - 600
    End If
    .Top = lblAuswahl(0).Top
End With
For i% = 1 To (AnzLblAnzahl% - 1)
    With lblAnzahl(i%)
        .Left = lblAnzahl(i% - 1).Left
        .Top = lblAnzahl(i% - 1).Top + TxtHe
    End With
Next i%



With tabStammdaten
    .Left = wpara.LinksX
    .Top = lblHeader(AnzLblHeader% - 1).Top + lblHeader(AnzLblHeader% - 1).Height + 450 * wpara.FaktorY
    .Width = flxarbeit(0).Width
    .Height = flxarbeit(0).Top + flxarbeit(0).Height - .Top - 240
    .Visible = False
End With

'picBack(0).Line (tabStammdaten.Left, tabStammdaten.Top)-(tabStammdaten.Left + tabStammdaten.Width, tabStammdaten.Top + tabStammdaten.Height), RGB(64, 64, 64), BF
'
With txtAuswahl(0)
'        .Appearance = 0
    .BackColor = vbWhite
    If (.Appearance = 1) Then
        Call wpara.ControlBorderless(txtAuswahl(0), 2, 2)
    Else
        Call wpara.ControlBorderless(txtAuswahl(0), 1, 1)
    End If
End With
With picBack(0)
    .ForeColor = RGB(180, 180, 180) ' vbWhite
    .FillStyle = vbSolid
    .FillColor = vbWhite
    RoundRect .hdc, (txtAuswahl(0).Left - 60) / Screen.TwipsPerPixelX, (txtAuswahl(0).Top - 30) / Screen.TwipsPerPixelY, (txtAuswahl(0).Left + txtAuswahl(0).Width + 60) / Screen.TwipsPerPixelX, (txtAuswahl(0).Top + txtAuswahl(0).Height + 15) / Screen.TwipsPerPixelY, 10, 10
End With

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

Call opBereich.ZeigeInfoZusatz(StammdatenPzn$)

FabsErrf = 99
If (StammdatenPzn$ <> "") Then
'    SQLStr$ = "SELECT * FROM Artikel WHERE PZN = " + StammdatenPzn
'    '    SQLStr = SQLStr + " AND LagerKz<>0"
'    FabsErrf = Artikel.OpenRecordset(ArtikelRec, SQLStr)
'    ArtikelRec.Close
    FabsErrf = 0
End If

If (FabsErrf% = 0) Then
    mnuBearbeitenInd(MENU_SF5).Enabled = True
Else
    mnuBearbeitenInd(MENU_SF5).Enabled = False
End If
cmdToolbar(12).Enabled = mnuBearbeitenInd(MENU_SF5).Enabled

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

'SetWindowLong frmAction.hwnd, GWL_WNDPROC, OldWinProc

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
                Call AuswahlKurzInfo
            End If
        ElseIf (txtAuswahl(0).Visible) Then
            Call StammdatenBefuellen(True, False)
        ElseIf (ArtikelAufLagernehmen%) Then
            Call DisableAuswahl(True)
            With lblAnzahl(1)
                .Visible = True
            End With
            EditAktiv = True
'            If (ArtikelAusMerkzettel%) Then
'                Call HoleArtikelAusMerkzettel
'                ArtikelAusMerkzettel% = 0
'            End If
            Call CheckObDirektLief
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
        MySendKeys "%DD", True
    
    Case MENU_F7
        Call PermanentInventur
    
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
'        ElseIf (para.Newline) And (tabStammdaten.Tab = 5) And (nlcmdF8.Enabled) Then
'            nlcmdF8.Value = True
'        ElseIf (para.Newline = 0) And (tabStammdaten.Tab = 5) And (cmdF8.Enabled) Then
'            cmdF8.Value = True
        Else
            txt$ = RTrim$(lblHeaderWert(1).Caption)
            Call ZusatzFenster(ZUSATZ_ARTIKEL, StammdatenPzn$, txt$)
        End If
    
    Case MENU_SF2
            txt$ = RTrim$(lblHeaderWert(1).Caption)
            Call AnzeigeFenster(TEXT_BESTELLSTATUS, StammdatenPzn$, txt$)
    
    Case MENU_SF3
        If (para.Newline) Then
            Call Bestellung
        Else
            frmBestellung.Show 1
        End If
    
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
        Call ZeigeStatistik(StammdatenPzn$)
        
    Case MENU_SF6
        If (para.Land = "D") Then
            If (para.Newline) Then
                frmnlAufTab.Show 1
            Else
                frmAufTab.Show 1
            End If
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
        With txtAuswahl(0)
            .text = LastTxt$
            .SetFocus
        End With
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

If (index = 0) Then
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
            ok = ArtikelAufLagernehmen%
            If (ok) Then
                Call DisableAuswahl(True)
                With lblAnzahl(1)
                    .Visible = True
                End With
                EditAktiv = True
                Call CheckObDirektLief
                ok = StammdatenSpeichern
            End If
            
    '        frmInStamm.Show 1
    '        If (Asatz& > 0) And (Ssatz& > 0) Then
    '            If (StammdatenSpeichern%) Then
    '                ok% = True
    '            End If
    '        End If
        End If
        If (ok%) Then
            frmCopyStat.Show 1
        Else
            Call MessageBox("Übernahme der Artikeldaten abgebrochen!", vbInformation)
        End If
    End If
Else
    Dim lPzn&
    
    If (Tsatz > 0) Then
        If (MessageBox("Achtung: " + vbCrLf + vbCrLf + "Dies ist ein Taxe-Artikel!" + vbCrLf + vbCrLf + "Vorgang trotzdem durchführen?", vbYesNo Or vbDefaultButton2, "PZN übertragen") <> vbYes) Then
            Call DefErrPop: Exit Sub
        End If
    End If
    
    Dim sPzn$
    sPzn$ = ""
    Do
        sPzn$ = Trim(MyInputBox("Auf folgende PZN übertragen:", "PZN übertragen", sPzn$))
        If (sPzn$ = "") Then
            Call DefErrPop: Exit Sub
        End If
        
        If (Len(sPzn) = 8) Then
'            Dim lPzn&
            lPzn& = xVal(sPzn$)
            'If (lPzn >= 18000000) And (lPzn < 18400000) Then
            If (lPzn >= 80000000) And (lPzn < 84000000) Then
                Dim pzn_org$
                pzn_org = sPzn
                sPzn = MakePzn(sPzn$)
                If (sPzn$ <> pzn_org) Then
                    Call MessageBox("Prüfziffer wurde richtiggestellt !", vbInformation)
                End If
            End If
        End If
        
        Call CheckPzn(sPzn$)
        If (sPzn = "") Then
            Call MessageBox("Problem: " + vbCrLf + vbCrLf + "Dies ist keine gültige PZN !", vbOKOnly Or vbCritical, "PZN übertragen")
        Else
            lPzn = Val(sPzn)
'            If (lPzn < 18000000) Or (lPzn >= 18400000) Then
            If (lPzn < 80000000) Or (lPzn >= 84000000) Then
                If (MessageBox("Achtung: " + vbCrLf + vbCrLf + "Dies ist KEINE FREIE PZN !" + vbCrLf + vbCrLf + "Vorgang trotzdem durchführen?", vbYesNo Or vbDefaultButton2, "PZN übertragen") = vbYes) Then
                    Exit Do
                End If
            Else
                Exit Do
            End If
        End If
    Loop
    

    Dim ind%
    Dim sTabellen$, s2$
    sTabellen = "Abgaben,Adas3,Artikel,ArtikelInfo,BestellSperren,Lieferungen,Selbstangelegte,SonderPreise,"
    Do
        ind = InStr(sTabellen, ",")
        If (ind > 0) Then
            s2 = Left(sTabellen, ind - 1)
            sTabellen = Mid(sTabellen, ind + 1)
            
            SQLStr = "UPDATE " + s2 + " SET"
            SQLStr = SQLStr + " PZN=" + CStr(lPzn)
            SQLStr = SQLStr + " WHERE Pzn=" + StammdatenPzn$
            Call Artikel.ActiveConn.Execute(SQLStr, lRecs&, adExecuteNoRecords)
        Else
            Exit Do
        End If
    Loop

    Dim IstSQL%
    
    Dim sSqlDatabase$(2)
    sSqlDatabase(0) = "KunBezug" + sqlop.SqlGetSuffix
    sSqlDatabase(1) = "Fakt" + sqlop.SqlGetSuffix
    sSqlDatabase(2) = "Verkauf" + sqlop.SqlGetSuffix
    
    Dim sMdb$(2)
    sMdb(0) = "kunbezug.mdb"
    sMdb(1) = "fakt.mdb"
    sMdb(2) = "verkauf.mdb"
    
    Dim sTabelle$(2)
    sTabelle(0) = "Bezug,PharmCareMask,PharmCareWerte"
    sTabelle(1) = "FaktZeilen,OrgZeilen"
    sTabelle(2) = "Verkauf"
    
    Dim i%, erg%
    Dim h$
    For i = 0 To 2
        IstSQL = sqlop.SqlCheckDatabase(sSqlDatabase(i))
        If (IstSQL) Then
            Dim SqlConn As New ADODB.Connection
            Dim ErrNumber&
            h = sqlop.SqlConnectionString(IstSQL)
            SqlConn.ConnectionString = Left(h, Len(h) - 1) + sSqlDatabase(i) + "; Data Source=" + sqlop.SqlServer(IstSQL)
        
            SqlConn.CursorLocation = adUseClient
            SqlConn.CommandTimeout = 300
            On Error Resume Next
            Err.Clear
            SqlConn.Open
            ErrNumber = Err.Number
            On Error GoTo DefErr
            erg = (ErrNumber = 0)
            If (erg) Then
                sTabellen = sTabelle(i) + ","
                Do
                    ind = InStr(sTabellen, ",")
                    If (ind > 0) Then
                        s2 = Left(sTabellen, ind - 1)
                        sTabellen = Mid(sTabellen, ind + 1)
                        
                        SQLStr = "UPDATE " + s2 + " SET"
                        SQLStr = SQLStr + " PZN=" + CStr(lPzn)
                        SQLStr = SQLStr + " WHERE Pzn=" + StammdatenPzn$
                        Call SqlConn.Execute(SQLStr, lRecs&, adExecuteNoRecords)
                    Else
                        Exit Do
                    End If
                Loop
                SqlConn.Close
            End If
        Else
            Dim MdbDB As Database
            Set MdbDB = OpenDatabase(sMdb(i), False, False)
            sTabellen = sTabelle(i) + ","
            Do
                ind = InStr(sTabellen, ",")
                If (ind > 0) Then
                    s2 = Left(sTabellen, ind - 1)
                    sTabellen = Mid(sTabellen, ind + 1)
                    
                    SQLStr = "UPDATE " + s2 + " SET"
                    SQLStr = SQLStr + " PZN=" + CStr(lPzn)
                    SQLStr = SQLStr + " WHERE Pzn=" + StammdatenPzn$
                    MdbDB.Execute (SQLStr$)
                Else
                    Exit Do
                End If
            Loop
            MdbDB.Close
        End If
    Next

    If (LagerBewDB.DBvorhanden) Then
        LagerBewDB.OpenDB
        
        s2 = "Lagerbewegungen"
        SQLStr = "UPDATE " + s2 + " SET"
        SQLStr = SQLStr + " PZN=" + CStr(lPzn)
        SQLStr = SQLStr + " WHERE Pzn=" + StammdatenPzn$
        Call LagerBewDB.ActiveConn.Execute(SQLStr, lRecs&, adExecuteNoRecords)
        
        LagerBewDB.CloseDB
    End If

    Call MessageBox("Übertragen der PZN abgeschlossen !", vbInformation)
    
    Call EnableAuswahl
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

If (index < 2) Then
    KontrollenModus% = index
    frmVerfall.Show 1
ElseIf (index = 2) Then
    frmMerkzettel.Show 1
    If (StammdatenPzn$ <> "") Then
        txtAuswahl(0).text = StammdatenPzn$
        Call StammdatenBefuellen(True, True)
    End If
ElseIf (index = 3) Then
    frmTeurer.Show 1
ElseIf (index = 4) Then
    frmNeueRabattArtikel.Show 1
Else
    Call InfoTexteAusdruck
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

Private Sub mnuPackungen_Click()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("mnuPackungen_Click")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
Select Case DefErrAnswer(Err.Source, Err.Number, Err.Description, DefErrModul)
Case vbRetry
  Resume
Case vbIgnore
  Resume Next
End Select
End
DefErrEnd:
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!

frmSecurPharm.Show 1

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
ElseIf (index = 5) Then
    Call arttext.Reorg
ElseIf (VerfallDbOk) Then
    Call VerfallReorg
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

If (para.Newline) Then
    frmnlOptionen.Show 1
Else
    frmOptionen.Show 1
End If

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

Private Sub mnuSecurPharmAktiv_Click()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("mnuSecurPharmAktiv_Click")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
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
Dim l&

If (mnuSecurPharmAktiv.Caption = "Aktiv") Then
    If (MessageBox("Wollen Sie das SecurPharm-System temporär DEAKTIVIEREN?", vbYesNo Or vbDefaultButton2 Or vbQuestion) = vbYes) Then
        mnuSecurPharmAktiv.Caption = "INAKTIV"
        l& = WritePrivateProfileString("Allgemein", "Aktiv", "0", CurDir + "\SecurPh.ini")
    End If
Else
    If (MessageBox("Wollen Sie das SecurPharm-System wieder AKTIVIEREN?", vbYesNo Or vbDefaultButton1 Or vbQuestion) = vbYes) Then
        mnuSecurPharmAktiv.Caption = "Aktiv"
        l& = WritePrivateProfileString("Allgemein", "Aktiv", "1", CurDir + "\SecurPh.ini")
    End If
End If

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

Private Sub nlcmdF8_Click()
cmdF8.Value = True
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

Call wpara.InitForm(Me, UserSection$, INI_DATEI)
If (para.Newline = 0) Then
    Me.WindowState = vbMaximized
End If


'Me.WindowState = vbMaximized

'Me.Width = 640 * Screen.TwipsPerPixelX
'Me.Height = 600 * Screen.TwipsPerPixelY
'
'Vollbild% = 0
'For i% = 0 To 3
'    If (i% = 0) Then
'        Key$ = "StartX"
'    ElseIf (i% = 1) Then
'        Key$ = "StartY"
'    ElseIf (i% = 2) Then
'        Key$ = "BreiteX"
'    Else
'        Key$ = "HoeheY"
'    End If
'    h$ = Right$(String(10, "0") + Format(100000, "0"), 10)
'    l& = GetPrivateProfileString(INI_SECTION, Key$, h$, h$, 11, INI_DATEI)
'    h$ = Left$(h$, l&)
'    lVal& = Val(h$)
'    If (lVal& > 30000) Or (lVal& < 0) Then
'        Vollbild% = True
'        Exit For
'    End If
'Next i%
'
'If (Vollbild%) Then
'    Me.WindowState = vbMaximized
'Else
'    h$ = "00000"
'    l& = GetPrivateProfileString(INI_SECTION, "StartX", h$, h$, 6, INI_DATEI)
'    h$ = Left$(h$, l&)
'    lVal& = Val(h$)
'    Me.Left = lVal&
'
'    lVal& = 75
'    h$ = Format(lVal&, "00000")
'    l& = GetPrivateProfileString(INI_SECTION, "StartY", h$, h$, 6, INI_DATEI)
'    h$ = Left$(h$, l&)
'    lVal& = Val(h$)
'    Me.Top = lVal&
'
'    lVal& = Me.Width
'    h$ = Format(lVal&, "00000")
'    l& = GetPrivateProfileString(INI_SECTION, "BreiteX", h$, h$, 6, INI_DATEI)
'    h$ = Left$(h$, l&)
'    lVal& = Val(h$)
'    If (Me.Left + lVal& > wpara.WorkAreaWidth) Then
'        Me.WindowState = vbMaximized
'    Else
'        Me.Width = lVal&
'
'        lVal& = Me.Height
'        h$ = Format(lVal&, "00000")
'        l& = GetPrivateProfileString(INI_SECTION, "HoeheY", h$, h$, 6, INI_DATEI)
'        h$ = Left$(h$, l&)
'        lVal& = Val(h$)
'        If (Me.Top + lVal& > wpara.WorkAreaHeight) Then
'            Me.WindowState = vbMaximized
'        Else
'            Me.Height = lVal&
'        End If
'    End If
'End If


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
    
h$ = "N"
l& = GetPrivateProfileString(INI_SECTION, "Gemuese", "N", h$, 2, INI_DATEI)
h$ = Left$(h$, l&)
If (h$ = "J") Then
    Gemuese% = True
Else
    Gemuese% = False
End If
    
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
    Call wpara.InitFont(Me)
    Call opBereich.ResizeWindow

    flxarbeit(0).Rows = 1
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
Dim i%, j%, k%, l%, ind%, val2%, iLief%, KuNr%, hInd%, EinzelFlag%, col%, spBreite%
Dim val1&, lColor&, LagerId&, MaxWi&, ll&
Dim ZuzWert!, avp!, VglWert!
Dim dVal#, avpmin#, avpmax#
Dim h$, h2$, h3$, mKey$, pzn$, NnEkTyp$, sSqlDatabase$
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
flxStammdaten4(0).Rows = 14 '11
flxStammdaten4(1).Rows = 14
'flxStammdaten4(2).Rows = 5
flxStammdaten6(0).Rows = 1
flxStammdaten6(1).Rows = 1

chkStammdaten7(0).Enabled = True

If (NeuerLief%) Then
    pzn$ = Trim(txtAuswahl(0).text)
    If (Len(pzn) = 8) Then
        Dim lPzn&
        lPzn& = xVal(pzn$)
        'If (lPzn >= 18000000) And (lPzn < 18400000) Then
        If (lPzn >= 80000000) And (lPzn < 84000000) Then
            Dim pzn_org$
            pzn_org = pzn
            pzn = MakePzn(pzn$)
            If (pzn$ <> pzn_org) Then
                Call MessageBox("Prüfziffer wurde richtiggestellt !", vbInformation)
            End If
        End If
    End If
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
For i% = 0 To 3
    lblStammdatenZusatz2(i%).Caption = ""
    lblStammdatenZusatz2(i%).Visible = False
Next i%
For i% = 0 To 0
    lblStammdatenZusatz7(i%).Caption = ""
    lblStammdatenZusatz7(i%).Visible = False
Next i%

tabStammdaten.TabEnabled(0) = True
tabStammdaten.TabEnabled(1) = True

With lblAnzahl(1)
    .Width = lblAnzahlWert(0).Left + lblAnzahlWert(0).Width - .Left
    .FontBold = True
    .Caption = ""   '"LAGERND"
    .Visible = False
End With

If (Merkzettel) Then
    NeuerLief = 0
End If

If (NeuerLief%) Then
'    pzn$ = Trim(txtAuswahl(0).text)
    Call CheckPzn(pzn$)
    If (pzn$ <> "") Then
'        FabsErrf% = ast.IndexSearch(0, pzn$, FabsRecno&)
        SQLStr$ = "SELECT * FROM Artikel WHERE PZN = " + SqlPzn(pzn$)
        SQLStr = SQLStr + " AND LagerKz<>0"
        FabsErrf = Artikel.OpenRecordset(ArtikelRec, SQLStr)
        ArtikelRec.Close
    
        If (FabsErrf% <> 0) Then
            SQLStr$ = "SELECT * FROM TAXE WHERE PZN = " + SqlPzn(pzn$)
            'Set TaxeRec = TaxeDB.OpenRecordset(SQLStr$)
            On Error Resume Next
            TaxeRec.Close
            Err.Clear
            On Error GoTo DefErr
            TaxeRec.Open SQLStr, taxeAdoDB.ActiveConn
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
        If (Nsatz& = 0) Then
            Nsatz& = 1
        End If
    Else
        If (ArtikelAufLagernehmen%) Then
            With lblAnzahl(1)
                .Visible = True
            End With
        Else
            Call DefErrPop: Exit Sub
        End If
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
        
        SQLStr$ = "SELECT * FROM Artikel WHERE Id = " + CStr(FabsRecno)
        On Error Resume Next
        HilfstaxeRec.Close
        Err.Clear
        On Error GoTo DefErr
        HilfstaxeRec.Open SQLStr, Hilfstaxe.ActiveConn
        If Not (HilfstaxeRec.EOF) Then
            Call Hilfstaxe.DB2DOS(HilfstaxeRec)
            Hsatz = FabsRecno
        End If
        
        StammdatenPzn$ = ""
    Else
        SQLStr$ = "SELECT * FROM Artikel WHERE PZN = " + SqlPzn(StammdatenPzn$)
'        SQLStr = SQLStr + " AND LagerKz<>0"
        FabsErrf = Artikel.OpenRecordset(ArtikelRec, SQLStr)
        If (FabsErrf% = 0) Then
            Asatz = 1
            Ssatz = 1
            Nsatz = 1
            Merkzettel = Abs(ArtikelRec!LagerKz = 0)
        End If
        
        With lblAnzahl(1)
            .Visible = (Asatz > 0) And (Merkzettel = 0)
        End With
'        FabsErrf% = nnek.IndexSearch(0, StammdatenPzn$, FabsRecno&)
'        If (FabsErrf% = 0) Then
'            Nsatz& = FabsRecno&
'            nnek.GetRecord (FabsRecno& + 1)
'        End If
        
        SQLStr$ = "SELECT * FROM TAXE WHERE PZN = " + StammdatenPzn$
        'Set TaxeRec = TaxeDB.OpenRecordset(SQLStr$)
        On Error Resume Next
        TaxeRec.Close
        Err.Clear
        On Error GoTo DefErr
        TaxeRec.Open SQLStr, taxeAdoDB.ActiveConn
        If (TaxeRec.EOF = False) Then
            Tsatz& = 1
            If (Asatz& = 0) Then
                Call Taxe2ast(StammdatenPzn$)
            End If
        End If
        
        SQLStr$ = "SELECT * FROM Artikel WHERE PZN = " + SqlPzn(StammdatenPzn$)
        On Error Resume Next
        HilfstaxeRec.Close
        Err.Clear
        On Error GoTo DefErr
        HilfstaxeRec.Open SQLStr, Hilfstaxe.ActiveConn
        If Not (HilfstaxeRec.EOF) Then
            Call Hilfstaxe.DB2DOS(HilfstaxeRec)
            Hsatz = 1
        End If
        
        If Asatz& > 0 Then Call Ast2String(AltAsatz$)
        If Ssatz& > 0 Then Call Ass2String(AltSsatz$)
    End If
    
    If (StammdatenModus% > 1) And (Asatz& = 0) And (Tsatz& = 0) Then
        ast.pzn = ""
        ast.kurz = hTaxe.kurz
        ast.meng = hTaxe.meng
        ast.meh = hTaxe.meh
        ast.KurzNeu = hTaxe.KurzNeu
        ast.MengNeu = hTaxe.MengNeu
        
        tabStammdaten.TabEnabled(0) = False
        tabStammdaten.TabEnabled(1) = False
    End If
        
    txtHeader(0).text = ast.pzn
    txtHeader(1).text = Trim(ast.KurzNeu)
    txtHeader(2).text = Trim(ast.MengNeu)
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
'                Set AutIdemRec = AutIdemDB.OpenRecordset(SQLStr$)
                AutIdemRec.Open SQLStr, AutIdemDB.ActiveConn
                While Not (AutIdemRec.EOF)
                    h$ = h$ + Format(AutIdemRec!IndikbereichNr, "0") + ","
                    AutIdemRec.MoveNext
                Wend
                AutIdemRec.Close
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
'                .Width = fmeSenkrecht(1).Left - .Left
                .Width = txtStammdaten2(2).Left + txtStammdaten2(2).Width + 450 - .Left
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
'                .Width = fmeSenkrecht(1).Left - .Left
                .Width = txtStammdaten2(2).Left + txtStammdaten2(2).Width + 450 - .Left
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
'                    .Width = fmeSenkrecht(1).Left - .Left
                    .Width = txtStammdaten2(2).Left + txtStammdaten2(2).Width + 450 - .Left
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
    ElseIf (Hsatz <= 0) Then
        txtStammdaten(11).text = ""
        txtStammdaten(12).text = ""

        Dim sRec As New ADODB.Recordset
        SQLStr = "SELECT * FROM Selbstangelegte WHERE Pzn=" + StammdatenPzn
        sRec.Open SQLStr, Artikel.ActiveConn
        If Not (sRec.EOF) Then
            txtStammdaten(11).text = CheckNullStr(sRec!ATCCode)
            txtStammdaten(12).text = CheckNullStr(sRec!Indikation)
        End If
        sRec.Close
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
        
        If (txtStammdaten2(1).text <> "") Then
            If (val2% > 0) Then
                h$ = "(AVP fixiert)"
            Else
                h$ = "(AVP laut Taxe)"
            End If
            If (h$ <> "") Then
                With lblStammdatenZusatz2(3)
                    .Left = txtStammdaten2(13).Left + txtStammdaten2(13).Width + 120
                    .Top = lblStammdaten2(13).Top
'                    .Width = fm
                    .Caption = h$
                    .Visible = True
                End With
            End If
        End If
        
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
    
        
        
        EinzelFlag = 0
        For i% = 0 To 3
            If (ass.Max(i) > 0) Then
                EinzelFlag = True
            End If
        Next i%
        
        If (para.Newline) Then
            nlcmdF8.Enabled = Not (EinzelFlag)
            nlcmdF8.Visible = Not (EinzelFlag)
        Else
            cmdF8.Enabled = Not (EinzelFlag)
            cmdF8.Visible = Not (EinzelFlag)
        End If
        
        With flxStammdaten6(0)
            h$ = "Max"
            h$ = h$ + vbTab + Format(ass.tplatz, "0")
            For i% = 0 To 3
'                If (ass.Max(i%) > 128) Then
'                    h$ = h$ + vbTab + Format(ass.Max(i%) - 256, "0")
'                Else
'                    h$ = h$ + vbTab + Format(ass.Max(i%), "0")
'                End If
                h$ = h$ + vbTab + Format(ass.Max(i%), "0")
            Next i%
            .AddItem h$
            flxStammdaten3(1).AddItem h$
        
            h$ = "Min"
            h$ = h$ + vbTab + Format(ass.tmm, "0")
            For i% = 0 To 3
'                If (ass.min(i%) > 128) Then
'                    h$ = h$ + vbTab + Format(ass.min(i%) - 256, "0")
'                Else
'                    h$ = h$ + vbTab + Format(ass.min(i%), "0")
'                End If
                h$ = h$ + vbTab + Format(ass.min(i%), "0")
            Next i%
            .AddItem h$
            flxStammdaten3(1).AddItem h$
        
            h$ = "Ist"
            h$ = h$ + vbTab + Format(ass.tlager, "0")
            For i% = 0 To 3
'                If (ass.akt(i%) > 128) Then
'                    h$ = h$ + vbTab + Format(ass.akt(i%) - 256, "0")
'                Else
'                    h$ = h$ + vbTab + Format(ass.akt(i%), "0")
'                End If
                h$ = h$ + vbTab + Format(ass.akt(i%), "0")
            Next i%
            .AddItem h$
            flxStammdaten3(1).AddItem h$
        
            .FillStyle = flexFillRepeat
            If (EinzelFlag) Then
                col% = 2
                
                .row = 1
                .col = 1
                .RowSel = .Rows - 1
                .ColSel = .col
                .CellBackColor = .BackColor
                
                .row = 1
                .col = col%
                .RowSel = .Rows - 1
                .ColSel = .Cols - 1
                .CellBackColor = vbWhite
            Else
                col% = 1
                
                .row = 1
                .col = col%
                .RowSel = .Rows - 1
                .ColSel = .col
                .CellBackColor = vbWhite
            End If
            .RowSel = .row
            .ColSel = .col
            .FillStyle = flexFillSingle
        End With
        
        With flxStammdaten6(1)
            .Rows = 4
            .Cols = 2
            .FixedRows = 1
            .FixedCols = 1
            
            h$ = "^Lagerstand"
            h2$ = ""
            h$ = h$ + "|^" + "Filiale"
            h2$ = h2$ + vbTab + "10002"
            
            With lstSortierung
                .Clear
                    
                If (LagerOk) Then
                    SQLStr = "SELECT * FROM LagerEinteilung WHERE PZN=" + StammdatenPzn
                    SQLStr = SQLStr + " AND LagerId<10000"
                    Set LagerRec = LagerDB.OpenRecordset(SQLStr)
                    Do
                        If (LagerRec.EOF) Then
                            Exit Do
                        End If
                        
                        h3$ = KompletterLagerName(LagerRec!LagerId) + Space$(50) + CheckNullStr(LagerRec!LagerId)
                        .AddItem h3$
                        
                        LagerRec.MoveNext
                    Loop
                    
                    h$ = h$ + "|^" + "Automat"
                    h2$ = h2$ + vbTab + "10001"
                    For i% = 1 To .ListCount
                        h3$ = .List(i - 1)
                        h2$ = h2$ + vbTab + CStr(Val(Right$(h3$, 5)))
                        h3$ = Trim(Left$(h3$, Len(h3) - 5))
                        h = h + "|^" + h3$
                    Next i%
                End If
            End With
            
        '    h$ = h$ + "|"
            .FormatString = h$
            
'            .Rows = 1
            .AddItem h2$
                
            Font.Bold = True
            .ColWidth(0) = TextWidth(String(10, "X"))
            For i% = 1 To (.Cols - 1)
                .ColWidth(i%) = TextWidth(String(10, "9"))
            Next i%
            Font.Bold = False
            
            spBreite% = 0
            For i% = 0 To .Cols - 1
                If (.ColWidth(i%) > 0) Then
                    .ColWidth(i%) = .ColWidth(i%) + TextWidth("X")
                End If
                spBreite% = spBreite% + .ColWidth(i%)
            Next i%
            .Width = spBreite% '+ 90
            MaxWi = picStammdatenBackLeer.Width - 1200
    
            If (lstSortierung.ListCount > 0) Then
                .RowHeight(0) = flxStammdaten6(0).RowHeight(0) * 3
            Else
                .RowHeight(0) = flxStammdaten6(0).RowHeight(0)
            End If
            .RowHeight(4) = 0
            .Height = .RowHeight(0) + 3 * flxStammdaten6(0).RowHeight(1) '+ 90
            If (.Width > MaxWi) Then
                .ScrollBars = flexScrollBarHorizontal
                .Width = MaxWi
                .Height = .Height + wpara.FrmScrollHeight
            Else
                .ScrollBars = flexScrollBarNone
            End If
            
            If (.Cols > 3) Then
                .FillStyle = flexFillRepeat
                .row = 0
                .col = 3
                .RowSel = .row
                .ColSel = .Cols - 1
                .CellAlignment = flexAlignRightCenter
                .FillStyle = flexFillSingle
            End If
            
            If (LagerOk) And (.Cols >= 3) Then
                If (Val(Left$(.TextMatrix(4, 2), 6)) = "10001") Then
                    .FillStyle = flexFillRepeat
                    .row = 0
                    .col = 2
                    .RowSel = .Rows - 1
                    .ColSel = .col
                    .CellBackColor = wpara.FarbeDunklerBereich
                    .FillStyle = flexFillSingle
                End If
            End If
            
            .row = 1
            .col = 1
            .ColSel = .col
        End With
        With flxStammdaten6(1)
'            .Rows = 2
            
            .TextMatrix(1, 0) = "Max"
            .TextMatrix(1, 1) = Format(ass.fplatz, "0")
            .TextMatrix(2, 0) = "Min"
            .TextMatrix(2, 1) = Format(ass.fmm, "0")
            .TextMatrix(3, 0) = "Ist"
            .TextMatrix(3, 1) = Format(ass.flager, "0")
        
            If (LagerOk) Then
                SQLStr = "SELECT * FROM LagerEinteilung WHERE PZN=" + StammdatenPzn
                Set LagerRec = LagerDB.OpenRecordset(SQLStr)
                Do
                    If (LagerRec.EOF) Then
                        Exit Do
                    End If
                    
                    LagerId = LagerRec!LagerId
                    For i% = 2 To (.Cols - 1)
                        If (Val(Left$(.TextMatrix(4, i%), 6)) = LagerId) Then
                            .TextMatrix(1, i) = CStr(CheckNullLong(LagerRec!Max))
                            .TextMatrix(2, i) = CStr(CheckNullLong(LagerRec!min))
                            .TextMatrix(3, i) = CStr(CheckNullLong(LagerRec!Ist))
                            Exit For
                        End If
                    Next i%
                    
                    LagerRec.MoveNext
                Loop
            End If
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
    
        txtStammdaten3(17).text = Format(ass.BesorgerVorrat, "0")
        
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
    
        
'        flxStammdaten4(2).Rows = 1
'        For i% = 4 To 0 Step -1
'            h2$ = ""
'            If (LieferantenDbOk) Then
'                h = ""
'                SQLStr$ = "SELECT * FROM Lieferanten WHERE LiefNr =" + Str$(ass.llief(i%))
'                LieferantenRec.Open SQLStr, Lieferanten.ActiveConn
'                If (LieferantenRec.RecordCount <> 0) Then
'                    h$ = CheckNullStr(LieferantenRec!kurz)
'                End If
'                LieferantenRec.Close
'            Else
'                Call lif.GetRecord(ass.llief(i%) + 1)
'                h$ = lif.kurz
'            End If
'            h$ = Trim$(h$)
'            If (h$ <> "") Then
'                If (Asc(Left$(h$, 1)) >= 32) Then
'                    h$ = h$ + " (" + Mid$(Str$(ass.llief(i%)), 2) + ")"
'                    h2$ = h$
'                End If
'            End If
'
'            h$ = sDate(ass.lldat(i%))
'            h$ = h$ + vbTab + h2$
'            h$ = h$ + vbTab + Format(ass.llrm(i%), "0")
'            h$ = h$ + vbTab + Format(ass.llnm(i%), "0")
'            flxStammdaten4(2).AddItem h$
'        Next i%
        
'        With flxStammdaten4(2)
        With flxStammdaten2(0)
            .Rows = 1
        
            SQLStr$ = "SELECT * FROM Lieferungen WHERE PZN = " + StammdatenPzn
            SQLStr = SQLStr + " ORDER BY BelegDatum DESC"
            LieferungenRec.Open SQLStr, Artikel.ActiveConn
            Do
                If (LieferungenRec.EOF) Then
                    Exit Do
                End If
                
                h2$ = ""
                If (LieferantenDbOk) Then
                    h = ""
                    SQLStr$ = "SELECT * FROM Lieferanten WHERE LiefNr =" + Str$(LieferungenRec!LiefNr)
                    LieferantenRec.Open SQLStr, Lieferanten.ActiveConn
                    If (LieferantenRec.RecordCount <> 0) Then
                        h$ = CheckNullStr(LieferantenRec!kurz)
                    End If
                    LieferantenRec.Close
                Else
                    Call lif.GetRecord(LieferungenRec!LiefNr + 1)
                    h$ = lif.kurz
                End If
                h$ = Trim$(h$)
                If (h$ <> "") Then
                    If (Asc(Left$(h$, 1)) >= 32) Then
                        h$ = h$ + " (" + Mid$(Str$(LieferungenRec!LiefNr), 2) + ")"
                        h2$ = h$
                    End If
                End If
                
                NnEkTyp$ = Format(LieferungenRec!art, "0")
                For j% = 0 To 9
                    If (Val(Left$(NnEkTypen$(j%), 2)) = LieferungenRec!art) Then
                        NnEkTyp$ = NnEkTypen$(j%)
                    End If
                Next j%
            
                h$ = Format(LieferungenRec!BelegDatum, "DDMMYY")
                h$ = h$ + vbTab + h2$
                h$ = h$ + vbTab + Format(LieferungenRec!rm, "0")
                h$ = h$ + vbTab + Format(LieferungenRec!NR, "0")
        
                h$ = h$ + vbTab
                If (LieferungenRec!RetMenge > 0) Then
                    h$ = h$ + Format(LieferungenRec!RetMenge, "0")
                End If
                h$ = h$ + vbTab + NnEkTyp$  'Format(nnek.art(i%), "0")
                h$ = h$ + vbTab + Format(LieferungenRec!NNAEP, "0.00")
                h$ = h$ + vbTab + CheckNullStr(LieferungenRec!Beleg)
                .AddItem h$
                
                If (.Rows >= 11) Then
                    Exit Do
                End If
                
                LieferungenRec.MoveNext
            Loop
            LieferungenRec.Close
        End With
        flxStammdaten4(2).Visible = False
        
'        With flxStammdaten4(0)
'            .Rows = 1
'            For i% = 9 To 0 Step -1
'                h$ = sDate(ass.vkdat(i%))
'                h$ = h$ + vbTab + Format(ass.vkmng(i%), "0")
'                .AddItem h$
'            Next i%
'        End With
'        With flxStammdaten4(1)
'            .Rows = 1
'            For i% = 17 To 0 Step -1
'                h$ = sDate(ass.vkmon(i%))
'                h$ = h$ + vbTab + Format(ass.vkmmng(i%), "0")
'                .AddItem h$
'            Next i%
'        End With
        
        With flxStammdaten4(0)
            .Rows = 1
            
            SQLStr$ = "SELECT * FROM Abgaben WHERE PZN = " + StammdatenPzn
            SQLStr = SQLStr + " ORDER BY Datum DESC"
            AbgabenRec.Open SQLStr, Artikel.ActiveConn
            Do
                If (AbgabenRec.EOF) Then
                    Exit Do
                End If
                
                h$ = Format(AbgabenRec!datum, "DDMMYY")
                h$ = h$ + vbTab + Format(AbgabenRec!AbgabeMenge, "0")
                .AddItem h$
                
                AbgabenRec.MoveNext
            Loop
            AbgabenRec.Close
        End With
    
        With flxStammdaten4(1)
            For i = 1 To 12
                .TextMatrix(i, 0) = para.MonatKurz(i%)
            Next i
            .TextMatrix(13, 0) = "Summe"
            
            Call artstat.StatistikRechnen(StammdatenPzn)
            For i = 0 To 2
                For j = 1 To 12
                    k = DateDiff("m", "01." + Format(j, "00") + "." + Format(Year(Now) - i, "0000"), Now) + 1
                    If (k > 0) Then
                        If (artstat.MonatsWert(k) > 0) Then
                            .TextMatrix(j, i + 1) = CStr(artstat.MonatsWert(k))
                        End If
                    End If
                Next j
                If (artstat.JahresWert(Year(Now) - i) > 0) Then
                    .TextMatrix(13, i + 1) = CStr(artstat.JahresWert(Year(Now) - i))
                End If
            Next i
            
            .BackColor = vbButtonFace
            
            .FillStyle = flexFillRepeat
            .row = 13
            .col = 0
            .RowSel = .row
            .ColSel = .Cols - 1
            .CellFontBold = True
            .FillStyle = flexFillSingle
        End With
    End If

    
'    If (Nsatz& > 0) Then
'        flxStammdaten2(0).Rows = 1
'
'        For i% = 0 To 4
'            h2$ = ""
'            If (LieferantenDbOk) Then
'                h = ""
'                SQLStr$ = "SELECT * FROM Lieferanten WHERE LiefNr =" + Str$(nnek.LiefNr(i%))
'                LieferantenRec.Open SQLStr, Lieferanten.ActiveConn
'                If (LieferantenRec.RecordCount <> 0) Then
'                    h$ = CheckNullStr(LieferantenRec!kurz)
'                End If
'                LieferantenRec.Close
'            Else
'                Call lif.GetRecord(nnek.LiefNr(i%) + 1)
'                h$ = lif.kurz
'            End If
'            h$ = Trim$(h$)
'            If (h$ <> "") Then
'                If (Asc(Left$(h$, 1)) >= 32) Then
'                    h$ = h$ + " (" + Mid$(Str$(nnek.LiefNr(i%)), 2) + ")"
'                    h2$ = h$
'                End If
'            End If
'
'            NnEkTyp$ = Format(nnek.Art(i%), "0")
'            For j% = 0 To 9
'                If (Val(Left$(NnEkTypen$(j%), 2)) = nnek.Art(i%)) Then
'                    NnEkTyp$ = NnEkTypen$(j%)
'                End If
'            Next j%
'
'            h$ = sDate(nnek.BelegDat(i%))
'            h$ = h$ + vbTab + nnek.Beleg(i%)
'            h$ = h$ + vbTab + h2$
'            h$ = h$ + vbTab + Format(nnek.lm(i%), "0")
'            h$ = h$ + vbTab
'            If (nnek.RetMenge(i%) > 0) Then
'                h$ = h$ + Format(nnek.RetMenge(i%), "0")
'            End If
'            h$ = h$ + vbTab + Format(nnek.RM(i%), "0")
'            h$ = h$ + vbTab + NnEkTyp$  'Format(nnek.art(i%), "0")
'            h$ = h$ + vbTab + Format(nnek.NNAEP(i%), "0.00")
'            flxStammdaten2(0).AddItem h$
'        Next i%
'    End If
    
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
'                .Width = fmeSenkrecht(6).Left - .Left
                .Width = txtStammdaten7(2).Left + txtStammdaten7(2).Width + 450 - .Left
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
        
        With chkStammdaten7(0)
            .Value = Abs(HilfstaxeRec!Emballage)
            .Enabled = Not (tabStammdaten.TabEnabled(0))
        End With
    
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
    
    If (VerfallDbOk) Then
        Call VerfallBefuellen
    End If
        
    
    flxStammdaten5(0).Rows = 1
    If (KunBezugDbOk) Then
        If (Val(StammdatenPzn$) > 0) Then
            sSqlDatabase = "KunBezug" + sqlop.SqlGetSuffix
            KunBezugSQL = sqlop.SqlCheckDatabase(sSqlDatabase)
            If (KunBezugSQL) Then
                Dim erg%
                Dim ErrNumber&
                
                h = sqlop.SqlConnectionString(KunBezugSQL)
                KunBezugConn.ConnectionString = Left(h, Len(h) - 1) + sSqlDatabase + "; Data Source=" + sqlop.SqlServer(KunBezugSQL)
            
                KunBezugConn.CursorLocation = adUseClient
                KunBezugConn.CommandTimeout = 300
                On Error Resume Next
                Err.Clear
                KunBezugConn.Open
                ErrNumber = Err.Number
                On Error GoTo DefErr
                erg = (ErrNumber = 0)
                If (erg) Then
                    SQLStr$ = "SELECT * FROM PharmCareMask WHERE PZN = " + StammdatenPzn$
                    SQLStr$ = SQLStr$ + " ORDER BY LaufNr"
                    On Error Resume Next
                    PhCareAdoRec.Close
                    Err.Clear
                    On Error GoTo DefErr
                    PhCareAdoRec.Open SQLStr$, KunBezugConn
                    For i% = 1 To 20
                        If (PhCareAdoRec.EOF) Then
                            Exit For
                        End If
                        
                        h$ = Trim(CheckNullStr(PhCareAdoRec!Bezeichnung))
                        h$ = h$ + vbTab + PhCareTypen$(CheckNullLong(PhCareAdoRec!Typ) - 1)
                        h$ = h$ + vbTab + Format(CheckNullLong(PhCareAdoRec!Breite), "0")
                        h$ = h$ + vbTab + Trim(CheckNullStr(PhCareAdoRec!DefaultX))
                        flxStammdaten5(0).AddItem h$
                        
                        PhCareAdoRec.MoveNext
                    Next i%
                    PhCareAdoRec.Close
                    KunBezugConn.Close
                End If
            Else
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
            End If
        End If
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
'For i% = 1 To 7
'    fmeStammdaten(i% - 1).BackColor = lColor&
'Next i%

Call AuswahlKurzInfo

Call TaxeFachInfo

lblHeaderWert(0).Caption = StammdatenPzn$
If (NeuerLief%) Then
    lblHeaderWert(1).Caption = ""
Else
    h$ = Trim(ast.KurzNeu) + "    " + Trim(ast.MengNeu) + " " + Trim(ast.meh)
    If (Ssatz& = 0) Then
        h$ = h$ + "  (Nichtlagerartikel)"
    ElseIf (Merkzettel) Then
        h$ = h$ + "  (Merkzettelartikel)"
    Else
        h$ = h$ + "  (Lagerartikel)"
    End If
    lblHeaderWert(1).Caption = h$
End If

For i% = 1 To 3
    txtHeader(i%).Visible = (Tsatz& = 0) Or ((para.Land = "A") And (Asatz& > 0)) 'or NeuerLief%
Next i%
txtHeader(0).Visible = (StammdatenModus% > 0) And (NeuerLief%)

'If (Merkzettel%) Then
'    If (Asatz& = 0) Then
'        Asatz& = 1
'    End If
'    If (Ssatz& = 0) Then
'        Ssatz& = 1
'    End If
'End If


EditAktiv% = 0
StatistikEditAktiv% = 0
VerfallEditAktiv = 0
OrgPk% = -1
    
MerkzettelAktiv = 0

lstMerkzettel.Clear
ReDim MerkzettelBookmarks(0)
If (Merkzettel%) Then
    MerkzettelAktiv = True
'    EditAktiv% = True
    lstMerkzettel.AddItem StammdatenPzn
'    Call HoleArtikelAusMerkzettel
End If

Call DisableAuswahl(Merkzettel%)
DoEvents
            
If (para.MARS) And (Val(StammdatenPzn) > 0) Then
    SQLStr = "SELECT * FROM DocMorris"
    SQLStr = SQLStr + " WHERE pzn=" + StammdatenPzn
    sRec.Open SQLStr, Artikel.ActiveConn
    If (sRec.RecordCount <> 0) Then
        If (CheckNullDouble(sRec!VK) > 0) Then
            lblAnzahl(0).Caption = "Letzte Änderung"
            lblAnzahl(0).Font.Bold = False
            lblAnzahl(0).Width = lblAnzahlWert(0).Left - lblAnzahl(0).Left - 60
            lblAnzahl(0).Visible = True
            
            h$ = Space$(50)
            ll& = GetPrivateProfileString("LetzteAktionen", "DocMorrisImport", h$, h$, 51, "z:\user\SysManag.ini")
            h = Trim$(Left$(h$, ll&))
            lblAnzahlWert(0).Caption = h
            lblAnzahlWert(0).Visible = True
        End If
    End If
    sRec.Close
End If

Call DefErrPop
End Sub

Private Sub VerfallBefuellen()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("VerfallBefuellen")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
Select Case DefErrAnswer(Err.Source, Err.Number, Err.Description, DefErrModul)
Case vbRetry
  Resume
Case vbIgnore
  Resume Next
End Select
End
DefErrEnd:
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Dim ActMenge%

If (Val(StammdatenPzn) > 0) Then
    SQLStr$ = "SELECT * FROM VerfallDaten WHERE Pzn=" + StammdatenPzn
    SQLStr$ = SQLStr$ + " ORDER BY Verfall"
    Set VerfallRec2 = VerfallDB.OpenRecordset(SQLStr$)
    Do
        If (VerfallRec2.EOF) Then
            Exit Do
        End If
        
        ActMenge = CheckNullInt(VerfallRec2!menge)
        If (ActMenge > 0) Then
            flxStammdaten8(0).AddItem Str(VerfallRec2!Id) + vbTab + Format(VerfallRec2!Verfall, "MMYY") + vbTab + Str(ActMenge) + vbTab + Str(ActMenge)
        End If
        
        VerfallRec2.MoveNext
    Loop
End If

'VerfallDB.Close

With flxStammdaten8(0)
    .AddItem vbTab + "(neu)"
    .row = 1
    .col = .Cols - 1
    .ColSel = .Cols - 1
End With
    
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
Dim i%, j%, k%, l%, ind%, iBevorratungsZeit%, AngebotePruefen%, KuNr%, iProfilNr%, iLief%, iDat%, NeuAufLager%
Dim phTyp%, phBreite%, ok%, pkInd%, OrgPoslag%, BenutzerNr%, iVal%
Dim LetztLiefDat%, iLlDat%, LetztLM%, iLLM%
Dim lKuNr&, lRecno&, FabsRecno2&, FabsRecno3&, LagerId&, lRecs&, StdMenge&
Dim dVal#, iFakturenRabatt#, dFap#, OrgAvp#, TaxeAvp#
Dim h$, h2$, h3$, sKurz$, NewVersNr$, NewAlpha$, NewMatch$, NewEan$, aMatch$, sDebug$
Dim phText$, phVorschlag$, mKey$, AktAsatz$, AktSsatz$, OrgLac$, NGrösse$, Zuzahlung$, sSqlDatabase$
Dim SortierName$, Komprimiert$
Dim MatchArt As clsMatchArtikelADO
Dim MatchHilfsTaxe As clsMatchHilfsTaxeADO

StammdatenSpeichern% = 0
If (CheckControls% = 0) Then
    Call DefErrPop: Exit Function
End If

Set MatchArt = New clsMatchArtikelADO
Call MatchArt.InitMatch

OrgPoslag% = 0

If (Asatz& > 0) Then
    NeuAufLager = lblAnzahl(1).Visible  'True
    OrgLac = ""
    OrgAvp = 0
    
    With ast
        .pzn = lblHeaderWert(0).Caption
        .kurz = Left$(Trim(txtHeader(1).text) + Space$(50), Len(.kurz))
        .meng = Right$(Space$(50) + Trim(txtHeader(2).text), Len(.meng))
        .meh = Left$(Trim(txtHeader(3).text) + Space$(50), Len(.meh))
'        .meh = Right$(Space$(50) + Trim(txtHeader(3).text), Len(.meh))
        
        .KurzNeu = Trim(txtHeader(1).text)
        .MengNeu = Trim(txtHeader(2).text)
        sKurz$ = ast.KurzNeu + ast.MengNeu + ast.meh
'        If (para.Land = "D") Then
'            sKurz$ = sKurz$ + vbTab + Right$(Space$(10) + Trim(txtStammdaten(15).text), Len(ast.Vnr))
'        End If
    End With
    NewAlpha$ = MatchArt.MakeMatchCode(sKurz$, 2)
'    h2$ = Mid$(NewAlpha$, 11, 3)
'    Call CharToOem(NewAlpha$, NewAlpha$)
'    If (para.Land = "D") Then
'        Mid$(NewAlpha$, 11, 3) = h2$
'    End If
        
    If (para.Land = "A") Then
        h2$ = Left$(ast.kurz, 10)
        NewMatch$ = MatchArt.MakeMatchCode(h2$, 1)
        Call CharToOem(NewMatch$, NewMatch$)
        ast.Vnr = Left$(Trim(txtStammdaten(8).text) + Space$(50), Len(ast.Vnr))
        NewMatch$ = Left$(NewMatch$ + Space$(6), 6) + MatchArt.MakeVnum(ast.Vnr)
    End If
    
    
        SortierName = ""
        Komprimiert = ""
        
        SQLStr$ = "SELECT * FROM TAXE WHERE PZN = " + SqlPzn(StammdatenPzn$)
        On Error Resume Next
        TaxeRec.Close
        Err.Clear
        On Error GoTo DefErr
        TaxeRec.Open SQLStr, taxeAdoDB.ActiveConn
        If (TaxeRec.EOF = False) Then
            SortierName = CheckNullStr(TaxeRec!SortierName)
            Komprimiert = CheckNullStr(TaxeRec!Komprimiert)
            StdMenge = CheckNullLong(TaxeRec!StdMenge)
            NGrösse = CheckNullStr(TaxeRec!NGrösse)
            Zuzahlung = CheckNullStr(TaxeRec!Zuzahlung)
        End If
        TaxeRec.Close
        
        If (SortierName = "") Then
            StdMenge = Val(ast.meng)
            NGrösse = "  "
            Zuzahlung = "       "
            
            sKurz$ = ast.kurz + Format(StdMenge, "00000")
            Komprimiert = MatchArt.MakeMatchCode(sKurz$, 2)
            SortierName = MakeSortierName(Komprimiert)
        End If

    
    SQLStr$ = "SELECT * FROM Artikel WHERE PZN = " + SqlPzn(StammdatenPzn$)
'    SQLStr = SQLStr + " AND LagerKz<>0"
    FabsErrf = Artikel.OpenRecordset(ArtikelRec, SQLStr)
    
    If (FabsErrf% = 0) Then
        If (NeuAufLager) Then
            NeuAufLager = (ArtikelRec!LagerKz = 0)
        End If
        OrgLac = ast.Lac
        OrgAvp = ast.avp
        OrgPoslag% = ass.poslag
        
        Call Ast2String(AktAsatz$)
        Call Ass2String(AktSsatz$)
        If (AltAsatz$ > "" And AltAsatz$ <> AktAsatz$) Or (AltSsatz$ > "" And AltSsatz$ <> AktSsatz$) Then
            sDebug$ = "Die Artikelstammdaten wurden inzwischen verändert." + vbCr + "Ihre Änderungen werden nicht gespeichert!"
            Call MessageBox(sDebug$, vbOKOnly Or vbInformation)
            Call DefErrPop: Exit Function
        End If
        
        If (txtHeader(1).Visible) Then
            SQLStr = "UPDATE Artikel SET"
            SQLStr = SQLStr + " SortierName='" + SortierName + "'"
            SQLStr = SQLStr + ", Komprimiert='" + Komprimiert + "'"
            SQLStr = SQLStr + ", StdMenge=" + CStr(StdMenge)
            SQLStr = SQLStr + ", NGrösse='" + NGrösse + "'"
            SQLStr = SQLStr + ", Zuzahlung='" + Zuzahlung + "'"
            SQLStr = SQLStr + " WHERE Pzn=" + StammdatenPzn$
            Call Artikel.ActiveConn.Execute(SQLStr, lRecs&, adExecuteNoRecords)
        End If
    Else
        SQLStr = "INSERT INTO Artikel (Pzn,SortierName,Komprimiert,StdMenge,NGrösse,Zuzahlung)"
        SQLStr = SQLStr + " VALUES (" + StammdatenPzn$ + "," + "'" + SortierName + "'" + "," + "'" + Komprimiert + "'"
        SQLStr = SQLStr + "," + CStr(StdMenge) + "," + "'" + NGrösse + "'" + "," + "'" + Zuzahlung + "'"
        SQLStr = SQLStr + ")"
        Call Artikel.ActiveConn.Execute(SQLStr, lRecs&, adExecuteNoRecords)
    End If
        
        FabsErrf = 0
    
'    If (FabsErrf% <> 0) Then
'        sDebug$ = "Speichern nicht durchführbar! Bitte Artikeldaten reorganisieren!"
'        Call MessageBox(sDebug$, vbOKOnly Or vbCritical)
'        Call DefErrPop: Exit Function
'    End If
        
'    If (Tsatz& = 0) Then
    If (txtHeader(1).Visible) Then
        With ast
            .kurz = Left$(Trim(txtHeader(1).text) + Space$(50), Len(.kurz))
            '.meng = Left$(Trim(txtHeader(2).text) + Space$(50), Len(.meng))
            .meng = Right$(Space$(50) + Trim(txtHeader(2).text), Len(.meng))
            .meh = Left$(Trim(txtHeader(3).text) + Space$(50), Len(.meh))
'            .meh = Right$(Space$(50) + Trim(txtHeader(3).text), Len(.meh))
        
            .KurzNeu = Trim(txtHeader(1).text)
            .MengNeu = Trim(txtHeader(2).text)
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
    
    TaxeAvp = xVal(txtStammdaten2(1).text)
    ast.ka = xVal(txtStammdaten2(13).text)
    If (OrgAvp <> ast.avp) And (TaxeAvp > 0) Then
        If (ast.avp <> TaxeAvp) Then
            ast.ka = 2
        Else
            ast.ka = 0
        End If
    End If
'    ast.ka = xVal(txtStammdaten2(13).text)
'    If (OrgAvp >= 0) And (OrgAvp <> ast.avp) Then
'        ast.ka = "2"
'    End If
            
    ast.kz = txtStammdaten5(0).text
    
    ast.mw = Format(cboStammdaten2(0).ListIndex, "0")
    
    If (para.Land = "A") And (Left$(txtStammdaten(10).text, 1) = "3") Then
        ast.meng2 = Right$(Space$(Len(ast.meng2)) + Trim(txtStammdaten(11).text), Len(ast.meng2))
        ast.pzn2 = txtStammdaten(12).text
    End If
    
'    ast.PutRecord (Asatz& + 1)
'
'    ast.GetFirstRecord
'    If (Asatz& > ast.ErstMax) Then
'        ast.ErstMax = Asatz&
'        ast.PutRecord (1)
'    End If
    
    
''''''''''''''''
    NewEan$ = CheckEan$(txtStammdaten3(0).text)
        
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
    
'    ass.pzn = lblHeaderWert(0).Caption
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
'    If (h$ = "") And (SsatzNeu%) Then
'        h$ = Format(Now, "DDMMYY")
'    End If
    If (NeuAufLager) Then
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
    
    ass.BesorgerVorrat = xVal(txtStammdaten3(17).text)
        
    If (Artikel.SqlServerDB) Then
        SQLStr$ = "DELETE Lieferungen WHERE Pzn = " + StammdatenPzn
    Else
        SQLStr$ = "DELETE * FROM Lieferungen WHERE Pzn = " + StammdatenPzn
    End If
    Call Artikel.ActiveConn.Execute(SQLStr, lRecs, adExecuteNoRecords)
    
    With flxStammdaten2(0)
        LetztLiefDat% = 0
        LetztLM% = 0
        For i% = 1 To (.Rows - 1)
            iLlDat% = iDate(.TextMatrix(i%, 0))
            If (iLlDat% <> 0) Then
                ass.lldat(0) = iLlDat%
                
                iLief% = 0
                h$ = .TextMatrix(i%, 1)
                ind% = InStr(h$, "(")
                If (ind% > 0) Then
                    h$ = Mid$(h$, ind% + 1)
                    h$ = Left$(h$, Len(h$) - 1)
                    iLief% = Val(h$)
                End If
                ass.llief(0) = iLief%
                
                ass.llrm(0) = xVal(.TextMatrix(i%, 2))
                ass.llnm(0) = xVal(.TextMatrix(i%, 3))
                iLLM% = ass.llrm(0) + ass.llnm(0)
                If (iLLM% > 0) Then
                    If (iLlDat% > LetztLiefDat%) Then
                        LetztLiefDat% = iLlDat%
                        LetztLM% = iLLM%
                    End If
                End If
                
                nnek.Beleg(0) = .TextMatrix(i%, 7)
                nnek.RetMenge(0) = xVal(.TextMatrix(i%, 4))
                nnek.art(0) = Val(Left$(.TextMatrix(i%, 5), 2))
                nnek.NNAEP(0) = xVal(.TextMatrix(i%, 6))
                
                h = sDate(iLlDat)
                h = Left(h, 2) + "." + Mid(h, 3, 2) + "." + "20" + Right(h, 2)
            
                SQLStr = "INSERT INTO Lieferungen (Pzn,BelegDatum,LiefNr,LM,RM,NR,RetMenge,Art,NNAEP,Beleg)"
                SQLStr = SQLStr + " VALUES (" + StammdatenPzn$ + "," + "'" + h + "'" + "," + CStr(iLief)
                SQLStr = SQLStr + "," + CStr(iLLM)
                SQLStr = SQLStr + "," + CStr(ass.llrm(0)) + "," + CStr(ass.llnm(0))
                SQLStr = SQLStr + "," + CStr(nnek.RetMenge(0)) + "," + CStr(nnek.art(0))
                SQLStr = SQLStr + "," + uFormat(nnek.NNAEP(0), "0.00") + "," + "'" + nnek.Beleg(0) + "'"
                SQLStr = SQLStr + ")"
                Call Artikel.ActiveConn.Execute(SQLStr, lRecs&, adExecuteNoRecords)
            End If
        Next i%
        If (LetztLiefDat% > 0) Then
            ass.lld = LetztLiefDat%
            ass.llm = LetztLM%
        End If
    End With

''    With flxStammdaten4(2)
'    With flxStammdaten2(0)
'        LetztLiefDat% = 0
'        LetztLM% = 0
'        For i% = 0 To 4
'            j% = 4 - i%
'
'            iLlDat% = iDate(.TextMatrix(i% + 1, 0))
'            ass.lldat(j%) = iLlDat%
'
'            iLief% = 0
'            h$ = .TextMatrix(i% + 1, 1)
'            ind% = InStr(h$, "(")
'            If (ind% > 0) Then
'                h$ = Mid$(h$, ind% + 1)
'                h$ = Left$(h$, Len(h$) - 1)
'                iLief% = Val(h$)
'            End If
'            ass.llief(j%) = iLief%
'
'            ass.llrm(j%) = xVal(.TextMatrix(i% + 1, 2))
'            ass.llnm(j%) = xVal(.TextMatrix(i% + 1, 3))
'            iLLM% = ass.llrm(j%) + ass.llnm(j%)
'            If (iLLM% > 0) Then
'                If (iLlDat% > LetztLiefDat%) Then
'                    LetztLiefDat% = iLlDat%
'                    LetztLM% = iLLM%
'                End If
'            End If
'        Next i%
'        If (LetztLiefDat% > 0) Then
'            ass.lld = LetztLiefDat%
'            ass.llm = LetztLM%
'        End If
'    End With
    
    With flxStammdaten6(0)
        ass.tplatz = xVal(.TextMatrix(1, 1))
        For i% = 0 To 3
'            ass.Max(i%) = xVal(.TextMatrix(1, i% + 2))
            iVal% = xVal(.TextMatrix(1, i% + 2))
'            If (iVal% < 0) Then
'                iVal% = iVal% + 256
'            End If
            ass.Max(i%) = iVal%
        Next i%
        
        ass.tmm = xVal(.TextMatrix(2, 1))
        For i% = 0 To 3
'            ass.min(i%) = xVal(.TextMatrix(3, i% + 2))
            iVal% = xVal(.TextMatrix(2, i% + 2))
'            If (iVal% < 0) Then
'                iVal% = iVal% + 256
'            End If
            ass.min(i%) = iVal%
        Next i%
        
        ass.tlager = xVal(.TextMatrix(3, 1))
        For i% = 0 To 3
'            ass.akt(i%) = xVal(.TextMatrix(2, i% + 2))
            iVal% = xVal(.TextMatrix(3, i% + 2))
'            If (iVal% < 0) Then
'                iVal% = iVal% + 256
'            End If
            ass.akt(i%) = iVal%
        Next i%
        
        If (LagerOk) Then
            ok% = 0
            For j% = 1 To 3
                For i% = 1 To 5
                    If (Val(.TextMatrix(j, i)) <> 0) Then
                        ok = True
                        Exit For
                    End If
                Next i
            Next j
            If (ok) Then
                LagerId = 10000
                SQLStr = "SELECT * FROM LagerEinteilung WHERE LagerId=" + CStr(LagerId)
                SQLStr = SQLStr + " AND PZN=" + StammdatenPzn
                Set LagerRec = LagerDB.OpenRecordset(SQLStr)
                If (LagerRec.EOF) Then
                    SQLStr = "INSERT INTO Lagereinteilung (LagerId,Pzn)"
                    SQLStr = SQLStr + " VALUES (" + CStr(LagerId) + "," + StammdatenPzn
                    SQLStr = SQLStr + ")"
                    LagerDB.Execute (SQLStr)
                    DBEngine.Idle dbRefreshCache
                End If
                
                ok = (i > 1)
            End If
        End If
    End With
    
    With flxStammdaten6(1)
        ass.fplatz = xVal(.TextMatrix(1, 1))
        ass.fmm = xVal(.TextMatrix(2, 1))
        ass.flager = xVal(.TextMatrix(3, 1))
        
        If (LagerOk) And (.Rows > 4) Then
            For i% = 1 To (.Cols - 1)
                LagerId = Val(Left$(.TextMatrix(4, i%), 6))
    
                ok = (i > 1)
                SQLStr = "SELECT * FROM LagerEinteilung WHERE LagerId=" + CStr(LagerId)
                SQLStr = SQLStr + " AND PZN=" + StammdatenPzn
                Set LagerRec = LagerDB.OpenRecordset(SQLStr)
                If (LagerRec.EOF) Then
                    ok% = 0
                    For j% = 1 To 3
                        If (Val(.TextMatrix(j, i)) <> 0) Then
                            ok = True
                            Exit For
                        End If
                    Next j
    
                    If (ok) Then
                        SQLStr = "INSERT INTO Lagereinteilung (LagerId,Pzn)"
                        SQLStr = SQLStr + " VALUES (" + CStr(LagerId) + "," + StammdatenPzn
                        SQLStr = SQLStr + ")"
                        LagerDB.Execute (SQLStr)
                        DBEngine.Idle dbRefreshCache
    
                        ok = (i > 1)
                    End If
                End If
                If (ok) Then
                    For j% = 0 To 2
                        iVal = Val(.TextMatrix(j + 1, i))
                        SQLStr = "UPDATE Lagereinteilung SET "
                        If (j% = 0) Then
                            SQLStr = SQLStr + "Max=" + CStr(iVal)
                        ElseIf (j% = 1) Then
                            SQLStr = SQLStr + "Min=" + CStr(iVal)
                        Else
                            SQLStr = SQLStr + "Ist=" + CStr(iVal)
                        End If
                        SQLStr = SQLStr + " WHERE LagerId=" + CStr(LagerId) + " AND PZN=" + StammdatenPzn
                        LagerDB.Execute (SQLStr)
                        DBEngine.Idle dbRefreshCache
                    Next j
                End If
    
    '            If (LagerId = LAGER_AUTOMAT) Then
    '                FabsErrf% = ast.IndexSearch(0, LagerPzn$, FabsRecno&)
    '                If (FabsErrf% = 0) Then
    '                    ast.GetRecord (FabsRecno& + 1)
    '                    ast.Lac = LagerRowa
    '                    ast.PutRecord (FabsRecno + 1)
    '                End If
    '            End If
            Next i
        End If
    End With
    
'    With flxStammdaten4(0)
'        For i% = 1 To (.Rows - 1)
'            j% = 9 - i% + 1
'            ass.vkdat(j%) = idate(.TextMatrix(i%, 0))
'            ass.vkmng(j%) = xval(.TextMatrix(i%, 1))
'        Next i%
'    End With
'    With flxStammdaten4(1)
'        For i% = 1 To (.Rows - 1)
'            j% = 17 - i% + 1
'            ass.vkmon(j%) = idate(.TextMatrix(i%, 0))
'            ass.vkmmng(j%) = xval(.TextMatrix(i%, 1))
'        Next i%
'    End With
    
    If (Artikel.SqlServerDB) Then
        SQLStr$ = "DELETE Abgaben WHERE Pzn = " + StammdatenPzn
    Else
        SQLStr$ = "DELETE * FROM Abgaben WHERE Pzn = " + StammdatenPzn
    End If
    Call Artikel.ActiveConn.Execute(SQLStr, lRecs, adExecuteNoRecords)
    
    With flxStammdaten4(0)
        For j% = 1 To (.Rows - 1)
            iDat% = iDate(.TextMatrix(j%, 0))
            If (iDat% <> 0) Then
                h = sDate(iDat)
                h = Left(h, 2) + "." + Mid(h, 3, 2) + "." + "20" + Right(h, 2)
                SQLStr = "INSERT INTO Abgaben (Pzn,Datum,AbgabeMenge)"
                SQLStr = SQLStr + " VALUES (" + StammdatenPzn + "," + "'" + h + "'" + "," + CStr(xVal(.TextMatrix(j%, 1)))
                SQLStr = SQLStr + ")"
                Call Artikel.ActiveConn.Execute(SQLStr, lRecs&, adExecuteNoRecords)
            End If
        Next j%
    End With

    
    ass.Lac2 = txtStammdaten(14).text
    ass.RowaUeberLagerKz = txtStammdaten3(16).text
        
    If (VerfallEditAktiv) Then
        Call VerfallSpeichern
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
'            ass.PutRecord (Ssatz& + 1)
        
            Call MessageBox("Ohne gültiges Passwort KEINE Lagerstandsänderung zulässig!" + vbCrLf + "Vorgang abgebrochen", vbExclamation)
        End If
    End If
'''''''''''''''''
    
    SQLStr = "UPDATE Artikel SET"
    SQLStr = SQLStr + " LagerKz=" + CStr(Abs(lblAnzahl(1).Visible))     '    CStr(1)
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
    If (para.Land = "A") Then
        SQLStr = SQLStr + ", ArtGruppe=" + CStr(ast.ArtGruppe)
        If (Left(ast.wg, 1) = "3") Then
            SQLStr = SQLStr + ", PZN2=" + CStr(Val(ast.pzn2))
            SQLStr = SQLStr + ", Menge2='" + ast.meng2 + "'"
        End If
    End If
    
    SQLStr = SQLStr + ", Poslag=" + CStr(ass.poslag)
    SQLStr = SQLStr + ", OptBM=" + uFormat(ass.opt, "0.0")
    SQLStr = SQLStr + ", Lief=" + CStr(ass.Lief)
    SQLStr = SQLStr + ", BM=" + CStr(ass.bm)
    SQLStr = SQLStr + ", MM=" + CStr(ass.mm)
    SQLStr = SQLStr + ", vBM=" + CStr(ass.vbm)
    SQLStr = SQLStr + ", vMM=" + CStr(ass.vmm)
    SQLStr = SQLStr + ", halt='" + SqlString(ass.halt) + "'"
            
'    h = sDate(ass.lld)
'    If (h = "") Then
'        h = "01.01.1980"
'    Else
'        h = Left(h, 2) + "." + Mid(h, 3, 2) + "." + "20" + Right(h, 2)
'    End If
    h = OpDatum2String(ass.lld)
    SQLStr = SQLStr + ", LetztLieferDatum='" + h + "'"
    
    SQLStr = SQLStr + ", LetztLieferMenge=" + CStr(ass.llm)
    
'    h = sDate(ass.abl1)
'    If (h = "") Then
'        h = "01.01.1980"
'    Else
'        h = Left(h, 2) + "." + Mid(h, 3, 2) + "." + "20" + Right(h, 2)
'    End If
    h = OpDatum2String(ass.abl1)
    SQLStr = SQLStr + ", AblaufDatum1='" + h + "'"
    
'    h = sDate(ass.abl2)
'    If (h = "") Then
'        h = "01.01.1980"
'    Else
'        h = Left(h, 2) + "." + Mid(h, 3, 2) + "." + "20" + Right(h, 2)
'    End If
    h = OpDatum2String(ass.abl2)
    SQLStr = SQLStr + ", AblaufDatum2='" + h + "'"
    
    SQLStr = SQLStr + ", Lag=" + CStr(ass.lag)
    SQLStr = SQLStr + ", pp='" + SqlString(ass.pp) + "'"
    SQLStr = SQLStr + ", Ean='" + SqlString(ass.ean) + "'"

'    h = sDate(ass.anlage)
'    If (h = "") Then
'        h = "01.01.1980"
'    Else
'        h = Left(h, 2) + "." + Mid(h, 3, 2) + "." + "20" + Right(h, 2)
'    End If
    h = OpDatum2String(ass.anlage)
    SQLStr = SQLStr + ", AnlageDatum='" + h + "'"

    SQLStr = SQLStr + ", TaraPlatz=" + CStr(ass.tplatz)
    SQLStr = SQLStr + ", TaraLager=" + CStr(ass.tlager)
    SQLStr = SQLStr + ", TaraMM=" + CStr(ass.tmm)
    SQLStr = SQLStr + ", FilialePlatz=" + CStr(ass.fplatz)
    SQLStr = SQLStr + ", FilialeLager=" + CStr(ass.flager)
    SQLStr = SQLStr + ", FilialeMM=" + CStr(ass.fmm)
    SQLStr = SQLStr + ", Pk=" + CStr(ass.pk)
    SQLStr = SQLStr + ", LagerBew='" + SqlString(ass.lagbew) + "'"
    SQLStr = SQLStr + ", Lac2='" + SqlString(ass.Lac2) + "'"
    SQLStr = SQLStr + ", RowaÜberlagerKz='" + SqlString(ass.RowaUeberLagerKz) + "'"
    
    SQLStr = SQLStr + ", BesorgerVorrat=" + CStr(ass.BesorgerVorrat)
    
    For i = 1 To 4
        SQLStr = SQLStr + ", TaraEinzelPlatz" + CStr(i) + "=" + CStr(ass.Max(i - 1))
        SQLStr = SQLStr + ", TaraEinzelLager" + CStr(i) + "=" + CStr(ass.akt(i - 1))
        SQLStr = SQLStr + ", TaraEinzelMM" + CStr(i) + "=" + CStr(ass.min(i - 1))
    Next i
    
    SQLStr = SQLStr + " WHERE Pzn=" + StammdatenPzn$
    Call Artikel.ActiveConn.Execute(SQLStr, lRecs&, adExecuteNoRecords)
    
    If (LagerOk) Then
        If ((OrgLac = RowaLac$) Or (OrgLac = RowaLacKuehl$)) And (ast.Lac <> OrgLac) Then
            SQLStr = "DELETE * FROM Lagereinteilung "
            SQLStr = SQLStr + " WHERE LagerId=" + CStr(LAGER_AUTOMAT) + " AND PZN=" + StammdatenPzn
            LagerDB.Execute (SQLStr)
            DBEngine.Idle dbRefreshCache
        ElseIf ((ast.Lac = RowaLac$) Or (ast.Lac = RowaLacKuehl$)) Then
            LagerId = LAGER_AUTOMAT
            SQLStr = "SELECT * FROM LagerEinteilung WHERE LagerId=" + CStr(LagerId)
            SQLStr = SQLStr + " AND PZN=" + StammdatenPzn
            Set LagerRec = LagerDB.OpenRecordset(SQLStr)
            If (LagerRec.EOF) Then
                SQLStr = "INSERT INTO Lagereinteilung (LagerId,Pzn)"
                SQLStr = SQLStr + " VALUES (" + CStr(LagerId) + "," + StammdatenPzn
                SQLStr = SQLStr + ")"
                LagerDB.Execute (SQLStr)
                DBEngine.Idle dbRefreshCache
            End If
        
        End If
    End If
    
    If (Tsatz <= 0) And (Hsatz <= 0) And (txtStammdaten(11).Locked = False) Then
        If (Val(StammdatenPzn$) > 0) Then
            SQLStr$ = "DELETE Selbstangelegte WHERE PZN = " + StammdatenPzn$
            Call Artikel.ActiveConn.Execute(SQLStr, lRecs&, adExecuteNoRecords)
            
            If (Trim(txtStammdaten(11).text) <> "") Or (Trim(txtStammdaten(12).text) <> "") Then
                SQLStr = "INSERT INTO Selbstangelegte (Pzn,ATCCode,Indikation) VALUES (" + StammdatenPzn + "," + "'" + Trim(txtStammdaten(11).text) + "','" + Trim(txtStammdaten(12).text) + "')"
                Call Artikel.ActiveConn.Execute(SQLStr, lRecs&, adExecuteNoRecords)
            End If
        End If
    End If
End If
    

If (KunBezugDbOk) Then
    sSqlDatabase = "KunBezug" + sqlop.SqlGetSuffix
    KunBezugSQL = sqlop.SqlCheckDatabase(sSqlDatabase)
    If (KunBezugSQL) Then
        Dim erg%
        Dim ErrNumber&
                
        h = sqlop.SqlConnectionString(KunBezugSQL)
        KunBezugConn.ConnectionString = Left(h, Len(h) - 1) + sSqlDatabase + "; Data Source=" + sqlop.SqlServer(KunBezugSQL)
    
        KunBezugConn.CursorLocation = adUseClient
        KunBezugConn.CommandTimeout = 300
        On Error Resume Next
        Err.Clear
        KunBezugConn.Open
        ErrNumber = Err.Number
        On Error GoTo DefErr
        erg = (ErrNumber = 0)
        If (erg) Then
            If (Val(StammdatenPzn$) > 0) Then
                SQLStr$ = "DELETE PharmCareMask WHERE PZN = " + StammdatenPzn$
                Call KunBezugConn.Execute(SQLStr, lRecs, adExecuteNoRecords)
            End If
        End If
    Else
        Set KunBezugDB = OpenDatabase("KunBezug.mdb", False, False)
        Set PhCareRec = KunBezugDB.OpenRecordset("PharmCareMask", dbOpenTable)
        PhCareRec.index = "Unique"
    
        If (Val(StammdatenPzn$) > 0) Then
            SQLStr$ = "DELETE * FROM PharmCareMask WHERE PZN = " + StammdatenPzn$
            KunBezugDB.Execute (SQLStr$)
        End If
    End If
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
                If (KunBezugSQL) Then
                    lRecs = 0
                    SQLStr = "INSERT INTO PharmCareMask (Pzn) VALUES (" + CStr(Val(StammdatenPzn$)) + ")"
                    Call KunBezugConn.Execute(SQLStr, lRecs, adExecuteNoRecords)
                    If (lRecs = 1) Then
                        Dim NewId&
                        
                        On Error Resume Next
                        PhCareAdoRec.Close
                        Err.Clear
                        On Error GoTo DefErr
                        SQLStr = "SELECT SCOPE_IDENTITY() AS NewID"
                        PhCareAdoRec.Open SQLStr$, KunBezugConn
                        If Not (PhCareAdoRec.EOF) Then
                            NewId& = CheckNullLong(PhCareAdoRec!NewId)
                        End If
                '        SqlLog = FreeFile
                '        Open "SQLOP.LOG" For Append As #SqlLog%
                '        s$ = "Identity: " + CStr(NewId)
                '        Print #SqlLog%, s
                '        Close #SqlLog%
                    
                        PhCareAdoRec.Close
                        SQLStr$ = "SELECT * FROM PharmCareMask WHERE Id=" + CStr(NewId)
                        PhCareAdoRec.Open SQLStr, KunBezugConn, adOpenDynamic, adLockOptimistic
                    
                        PhCareAdoRec!pzn = Val(StammdatenPzn)
                        PhCareAdoRec!LaufNr = j%
                        PhCareAdoRec!Bezeichnung = phText$
                        PhCareAdoRec!Breite = phBreite%
                        PhCareAdoRec!Typ = phTyp%
                        PhCareAdoRec!DefaultX = phVorschlag
                        PhCareAdoRec.Update
                    End If
                Else
                    PhCareRec.AddNew
                    PhCareRec!pzn = Val(StammdatenPzn)
                    PhCareRec!LaufNr = j%
                    PhCareRec!Bezeichnung = phText$
                    PhCareRec!Breite = phBreite%
                    PhCareRec!Typ = phTyp%
                    PhCareRec!Default = phVorschlag
                    PhCareRec.Update
                End If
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
    If (KunBezugSQL) Then
        KunBezugConn.Close
    Else
        KunBezugDB.Close
    End If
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
    
'If (Nsatz& > 0) Then
'    With flxStammdaten2(0)
'        For i% = 0 To 4
'            j% = i% ' 4 - i%
'            nnek.BelegDat(j%) = iDate(.TextMatrix(i% + 1, 0))
'            nnek.Beleg(j%) = .TextMatrix(i% + 1, 1)
'
'            iLief% = 0
'            h$ = .TextMatrix(i% + 1, 2)
'            ind% = InStr(h$, "(")
'            If (ind% > 0) Then
'                h$ = Mid$(h$, ind% + 1)
'                h$ = Left$(h$, Len(h$) - 1)
'                iLief% = Val(h$)
'            End If
'            nnek.LiefNr(j%) = iLief%
'
'            nnek.lm(j%) = xVal(.TextMatrix(i% + 1, 3))
'            nnek.RetMenge(j%) = xVal(.TextMatrix(i% + 1, 4))
'            nnek.RM(j%) = xVal(.TextMatrix(i% + 1, 5))
'
''            nnek.art(j%) = xVal(.TextMatrix(i% + 1, 5))
'            nnek.Art(j%) = Val(Left$(.TextMatrix(i% + 1, 6), 2))
'
'            nnek.NNAEP(j%) = xVal(.TextMatrix(i% + 1, 7))
'        Next i%
'    End With
'
'    nnek.PutRecord (Nsatz& + 1)
'End If
    
If (Hsatz& > 0) Then
'    If (Trim(StammdatenPzn$) = "") Then
    If (Val(StammdatenPzn$) = 0) Then
        StammdatenPzn$ = Trim(txtHeader(0).text)
    End If
'    If (Trim(StammdatenPzn$) = "") Then
    If (Val(StammdatenPzn$) = 0) Then
        StammdatenPzn$ = Space$(8)
    End If
    With hTaxe
        .pzn = StammdatenPzn$
        .kurz = Left$(Trim(txtHeader(1).text) + Space$(50), Len(.kurz))
        .meng = Left$(Trim(txtHeader(2).text) + Space$(50), Len(.meng))
        .meh = Left$(Trim(txtHeader(3).text) + Space$(50), Len(.meh))
        
        .KurzNeu = Trim(txtHeader(1).text)
        .MengNeu = Trim(txtHeader(2).text)
        sKurz$ = .KurzNeu '+ ast.meng + ast.meh
    End With
        
    Set MatchHilfsTaxe = New clsMatchHilfsTaxeADO
    Call MatchHilfsTaxe.InitMatch
    NewAlpha$ = MatchHilfsTaxe.MakeMatchCode(sKurz$, 2)
'    Call CharToOem(NewAlpha$, NewAlpha$)
    
    SortierName = ""
    Komprimiert = ""
    
    SQLStr$ = "SELECT * FROM TAXE WHERE PZN = " + SqlPzn(StammdatenPzn$)
    On Error Resume Next
    TaxeRec.Close
    Err.Clear
    On Error GoTo DefErr
    TaxeRec.Open SQLStr, taxeAdoDB.ActiveConn
    If (TaxeRec.EOF = False) Then
        SortierName = CheckNullStr(TaxeRec!SortierName)
        Komprimiert = CheckNullStr(TaxeRec!Komprimiert)
    End If
    TaxeRec.Close
    
    If (SortierName = "") Then
        StdMenge = Val(hTaxe.meng)
        sKurz$ = hTaxe.kurz + Format(StdMenge, "00000")
        Komprimiert = MatchArt.MakeMatchCode(sKurz$, 2)
        SortierName = MakeSortierName(Komprimiert)
    End If

    
    If (Val(StammdatenPzn$) = 0) And (NeuerLief) Then
        FabsErrf = 1
    Else
        If (Val(StammdatenPzn$) = 0) Then
            SQLStr$ = "SELECT * FROM Artikel WHERE Id = " + CStr(Hsatz)
        Else
            SQLStr$ = "SELECT * FROM Artikel WHERE PZN = " + SqlPzn(StammdatenPzn$)
        End If
        FabsErrf = Hilfstaxe.OpenRecordset(HilfstaxeRec, SQLStr)
    End If
    
    If (FabsErrf% = 0) Then
        If (txtHeader(1).Visible) Then
            SQLStr = "UPDATE Artikel SET"
            SQLStr = SQLStr + " SortierName='" + SortierName + "'"
            SQLStr = SQLStr + ", Komprimiert='" + Komprimiert + "'"
            If (Val(StammdatenPzn$) = 0) Then
                SQLStr = SQLStr + " WHERE Id=" + CStr(Hsatz)
            Else
                SQLStr = SQLStr + " WHERE Pzn=" + StammdatenPzn$
            End If
            Call Hilfstaxe.ActiveConn.Execute(SQLStr, lRecs&, adExecuteNoRecords)
        End If
    Else
        SQLStr = "INSERT INTO Artikel (Pzn,SortierName,Komprimiert)"
        SQLStr = SQLStr + " VALUES (" + CStr(Val(StammdatenPzn$)) + "," + "'" + SortierName + "'" + "," + "'" + Komprimiert + "'"
        SQLStr = SQLStr + ")"
        Call Hilfstaxe.ActiveConn.Execute(SQLStr, lRecs&, adExecuteNoRecords)
        If (Val(StammdatenPzn$) = 0) Then
            Dim sRec As New ADODB.Recordset
            SQLStr = "SELECT @@Identity AS NewID"
            sRec.Open SQLStr, Hilfstaxe.ActiveConn
            If Not (sRec.EOF) Then
                Hsatz = sRec!NewId
            End If
            sRec.Close
        End If
    End If
        
''    If (Trim(hTaxe.pzn) = "") Then
'    If (Val(StammdatenPzn$) = 0) Then
'        If (NeuerLief%) Then
'            FabsErrf% = 1
'        Else
''            FabsErrf% = 0
''            FabsRecno = Hsatz&
'
'            SQLStr$ = "SELECT * FROM Artikel WHERE Id = " + CStr(Hsatz)
'            On Error Resume Next
'            HilfstaxeRec.Close
'            Err.Clear
'            On Error GoTo DefErr
'            HilfstaxeRec.Open SQLStr, Hilfstaxe.ActiveConn
'            FabsErrf = Abs(HilfstaxeRec.EOF)
'            If (FabsErrf = 0) Then
'                SortierName = HilfstaxeRec!SortierName
'            End If
'        End If
'    Else
'        SQLStr$ = "SELECT * FROM Artikel WHERE PZN = " + SqlPzn(StammdatenPzn$)
'        On Error Resume Next
'        HilfstaxeRec.Close
'        Err.Clear
'        On Error GoTo DefErr
'        HilfstaxeRec.Open SQLStr, Hilfstaxe.ActiveConn
'        FabsErrf = Abs(HilfstaxeRec.EOF)
'    '    ArtikelRec.Close
'    End If
'
'    If (FabsErrf% = 0) Then
'        Call Hilfstaxe.DB2DOS(HilfstaxeRec)
'    Else
'        SortierName = ""
'        Komprimiert = ""
'
''        If (Trim(StammdatenPzn) <> "") Then
'        If (Val(StammdatenPzn$) <> 0) Then
'            SQLStr$ = "SELECT * FROM TAXE WHERE PZN = " + SqlPzn(StammdatenPzn$)
'            On Error Resume Next
'            TaxeRec.Close
'            Err.Clear
'            On Error GoTo DefErr
'            TaxeRec.Open SQLStr, taxeAdoDB.ActiveConn
'            If (TaxeRec.EOF = False) Then
'                SortierName = CheckNullStr(TaxeRec!SortierName)
'                Komprimiert = CheckNullStr(TaxeRec!Komprimiert)
'            End If
'            TaxeRec.Close
'        End If
'
'        If (SortierName = "") Then
'            SortierName = NewAlpha
'            Komprimiert = SortierName
'        End If
'
'        SQLStr = "INSERT INTO Artikel (Pzn,SortierName,Komprimiert)"
'        SQLStr = SQLStr + " VALUES (" + CStr(Val(StammdatenPzn$)) + "," + "'" + SortierName + "'" + "," + "'" + Komprimiert + "'"
'        SQLStr = SQLStr + ")"
'        Call Hilfstaxe.ActiveConn.Execute(SQLStr, lRecs&, adExecuteNoRecords)
'
'        FabsErrf = 0
'    End If
'
''    If (FabsErrf% <> 0) Then
''        Call MessageBox("Speichern nicht durchführbar! Bitte Hilfstaxe reorganisieren!", vbOKOnly Or vbCritical)
''        Call DefErrPop: Exit Function
''    End If
'
'    Hsatz& = FabsRecno&

    With hTaxe
        .pzn = StammdatenPzn$
        .kurz = Left$(Trim(txtHeader(1).text) + Space$(50), Len(.kurz))
        .meng = Left$(Trim(txtHeader(2).text) + Space$(50), Len(.meng))
        .meh = Left$(Trim(txtHeader(3).text) + Space$(50), Len(.meh))
        
        .KurzNeu = Trim(txtHeader(1).text)
        .MengNeu = Trim(txtHeader(2).text)
    End With
    
    With hTaxe
        .Aep = xVal(txtStammdaten7(0).text)
        .avp = xVal(txtStammdaten7(1).text)
        .kp = xVal(txtStammdaten7(2).text)
        .Gstufe = Right$(Space$(Len(.Gstufe)) + uFormat(xVal(txtStammdaten7(4).text), "0.000"), Len(.Gstufe))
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
        
        
        SQLStr = "UPDATE Artikel SET"
        'SQLStr = SQLStr + " LagerKz=" + CStr(LagerKz)
        'SQLStr = SQLStr + " SortierName='" + SortierName + "'"
        SQLStr = SQLStr + " Name='" + SqlString(Trim(hTaxe.KurzNeu)) + "'"
        SQLStr = SQLStr + ", Menge='" + Trim(hTaxe.MengNeu) + "'"
        SQLStr = SQLStr + ", Einheit='" + hTaxe.meh + "'"
        'SQLStr = SQLStr + ", Komprimiert='" + Komprimiert + "'"
        SQLStr = SQLStr + ", EK=" + uFormat(hTaxe.Aep, "0.00")
        SQLStr = SQLStr + ", VK=" + uFormat(hTaxe.avp, "0.00")
        SQLStr = SQLStr + ", KP=" + uFormat(hTaxe.kp, "0.00")
        SQLStr = SQLStr + ", GSTUFE=" + SqlString(hTaxe.Gstufe)
        SQLStr = SQLStr + ", MWST='" + SqlString(hTaxe.mw) + "'"
        'SQLStr = SQLStr + ", KzAufschlag='" + CStr(Val(ast.ka)) + "'"
        'SQLStr = SQLStr + ", WG=" + CStr(Val(ast.wg))
        'SQLStr = SQLStr + ", Herst='" + SqlString(ast.herst) + "'"
        'SQLStr = SQLStr + ", Lic='" + SqlString(ast.lic) + "'"
        'SQLStr = SQLStr + ", VC='" + SqlString(ast.vc) + "'"
        'SQLStr = SQLStr + ", GC='" + SqlString(ast.gc) + "'"
        'SQLStr = SQLStr + ", Lac='" + SqlString(ast.Lac) + "'"
        'SQLStr = SQLStr + ", Rez='" + SqlString(ast.rez) + "'"
        'SQLStr = SQLStr + ", Kas='" + SqlString(ast.kas) + "'"
        'SQLStr = SQLStr + ", Kasz='" + SqlString(ast.kasz) + "'"
        'SQLStr = SQLStr + ", Zuza=" + CStr(ast.zuza)
        'SQLStr = SQLStr + ", VNr='" + SqlString(ast.Vnr) + "'"
        'SQLStr = SQLStr + ", Kz='" + SqlString(ast.kz) + "'"
        'SQLStr = SQLStr + ", Abl='" + SqlString(ast.abl) + "'"
        SQLStr = SQLStr + ", Emballage=" + CStr(chkStammdaten7(0).Value)
        SQLStr = SQLStr + ", FloatMenge=" + uFormat(xVal(hTaxe.MengNeu), "0.000")
        
        If (Val(StammdatenPzn$) = 0) Then
            SQLStr = SQLStr + " WHERE Id = " + CStr(Hsatz)
'            SQLStr = SQLStr + " WHERE SortierName = '" + SortierName + "'"
        Else
            SQLStr = SQLStr + " WHERE Pzn=" + StammdatenPzn$
        End If
        Call Hilfstaxe.ActiveConn.Execute(SQLStr, lRecs&, adExecuteNoRecords)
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

'Private Function VerfallSpeichern%()
''DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
'Call DefErrFnc("VerfallSpeichern%")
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
'Dim i%, AblMonat%, AblJahr%, xAbl%, Ssatz%
'Dim ActMenge%
'Dim h$
'
'SQLStr$ = "DELETE * FROM VerfallDaten WHERE Pzn=" + StammdatenPzn
'VerfallDB.Execute (SQLStr$)
'
'With flxStammdaten8(0)
'    For i = .FixedRows To (.Rows - 1)
'        ActMenge = Val(.TextMatrix(i, 3))
'        If (ActMenge > 0) Then
'            h$ = .TextMatrix(i, 1)
'
'            AblMonat% = Mid$(h$, 1, 2)
'            AblJahr% = Mid$(h$, 3, 2)
'            AblMonat% = AblMonat% + 1
'            If (AblMonat% > 12) Then
'                AblMonat% = 1
'                AblJahr% = AblJahr% + 1
'            End If
'            h$ = "01" + Format(AblMonat%, "00") + Format(AblJahr%, "00")
'            xAbl% = iDate(h$) - 1
'            h$ = sDate(xAbl)
'
'
'            h = "'" + Left$(h, 2) + "." + Mid$(h, 3, 2) + ".20" + Mid(h, 5, 2) + " 00:00" + "'"
'            SQLStr = "INSERT INTO Verfalldaten (Pzn,Verfall,Menge) VALUES (" + StammdatenPzn + "," + h + "," + CStr(ActMenge) + ")"
'            VerfallDB.Execute (SQLStr)
'            DBEngine.Idle dbRefreshCache
'        End If
'    Next i
'End With
'
''FabsErrf% = ass.IndexSearch(0, VerfallPzn$, FabsRecno&)
''If (FabsErrf% = 0) Then
''    ssatz% = CInt(FabsRecno&)
''    ass.GetRecord (ssatz% + 1)
'
'    'Ablauf eintragen ------------------------------------------------------------
'    ass.abl1 = 0
'    ass.abl2 = 0
'
'    SQLStr$ = "SELECT * FROM VerfallDaten WHERE Pzn=" + StammdatenPzn
'    SQLStr$ = SQLStr$ + " AND (Menge>0)"
'    SQLStr$ = SQLStr$ + " ORDER BY Verfall"
'    Set VerfallRec2 = VerfallDB.OpenRecordset(SQLStr$)
'    For i = 1 To 2
'        If (VerfallRec2.EOF) Then
'            Exit For
'        End If
'
'        ActMenge = CheckNullInt(VerfallRec2!menge)
'        If (ActMenge > 0) Then
'            h = Format(VerfallRec2!Verfall, "DDMMYY")
'            xAbl = iDate(h)
'            If (i = 1) Then
'                ass.abl1 = xAbl
'                ass.abl2 = xAbl
'            Else
'                ass.abl2 = xAbl
'            End If
'        End If
'
'        VerfallRec2.MoveNext
'    Next i
'
''    ass.PutRecord (ssatz + 1)
''End If
'
'
'VerfallSpeichern% = True
'
'Call DefErrPop
'End Function

'Sub VerfallReorg()
''DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
'Call DefErrFnc("VerfallReorg")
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
'Dim i%, j%, ActMenge%, xAbl%, AnzDS%
'Dim ok%
'Dim h$, pzn$, AltKey$
'
'Call StartAnimation(Me, "Verfalldaten werden reorganisiert ...")
'
'AnzDS% = opBereich.ArbeitAnzZeilen * 10
'If (Artikel.SqlServerDB) Then
'    SQLStr$ = "SELECT TOP(" + CStr(AnzDS) + ")* FROM " + "Artikel"
'Else
'    SQLStr$ = "SELECT TOP " + CStr(AnzDS) + " * FROM " + "Artikel"
'End If
''SQLStr = SQLStr + " AND LagerKz<>0"
'SQLStr = SQLStr + " ORDER BY SortierName"
'On Error Resume Next
'ArtikelRec.Close
'Err.Clear
'On Error GoTo DefErr
'ArtikelRec.Open SQLStr, Artikel.ActiveConn
'
'Do
'    If (ArtikelRec.EOF) Then
'        If (Artikel.SqlServerDB) Then
'            SQLStr$ = "SELECT TOP(" + CStr(AnzDS) + ")* FROM " + "Artikel" + " WHERE SortierName>'" + AltKey + "'"
'        Else
'            SQLStr$ = "SELECT TOP " + CStr(AnzDS) + " * FROM " + "Artikel" + " WHERE SortierName>'" + AltKey + "'"
'        End If
''        SQLStr = SQLStr + " AND LagerKz<>0"
'        SQLStr = SQLStr + " ORDER BY SortierName"
'        On Error Resume Next
'        ArtikelRec.Close
'        Err.Clear
'        On Error GoTo DefErr
'        ArtikelRec.Open SQLStr, Artikel.ActiveConn
'    End If
'
'    If (ArtikelRec.EOF) Then
'        Exit Do
'    End If
'
'    AltKey$ = ArtikelRec!SortierName
'    Call Artikel.DB2DOS(ArtikelRec)
'
'    pzn$ = ass.pzn
'
'    ok% = True
'    If (Val(ass.pzn) = 0) Or (ass.pzn = "9999999") Then
'        ok% = 0
'    End If
'
'    If (ok) Then
'        'Ablauf eintragen ------------------------------------------------------------
'        ass.abl1 = 0
'        ass.abl2 = 0
'
'        SQLStr$ = "SELECT * FROM VerfallDaten WHERE Pzn=" + pzn
'        SQLStr$ = SQLStr$ + " AND (Menge>0)"
'        SQLStr$ = SQLStr$ + " ORDER BY Verfall"
'        Set VerfallRec2 = VerfallDB.OpenRecordset(SQLStr$)
'        For j = 1 To 2
'            If (VerfallRec2.EOF) Then
'                Exit For
'            End If
'
'            ActMenge = CheckNullInt(VerfallRec2!menge)
'            If (ActMenge > 0) Then
'                h = Format(VerfallRec2!Verfall, "DDMMYY")
'                xAbl = iDate(h)
'                If (j = 1) Then
'                    ass.abl1 = xAbl
'                    ass.abl2 = xAbl
'                Else
'                    ass.abl2 = xAbl
'                End If
'            End If
'
'            VerfallRec2.MoveNext
'        Next j
'
'        SQLStr = "UPDATE Artikel SET"
'
'        h = sDate(ass.abl1)
'        If (h = "") Then
'            h = "01.01.1980"
'        Else
'            h = Left(h, 2) + "." + Mid(h, 3, 2) + "." + "20" + Right(h, 2)
'        End If
'        SQLStr = SQLStr + " AblaufDatum1='" + h + "'"
'
'        h = sDate(ass.abl2)
'        If (h = "") Then
'            h = "01.01.1980"
'        Else
'            h = Left(h, 2) + "." + Mid(h, 3, 2) + "." + "20" + Right(h, 2)
'        End If
'        SQLStr = SQLStr + ", AblaufDatum2='" + h + "'"
'
'        SQLStr = SQLStr + " WHERE Pzn=" + pzn
'        Call Artikel.ActiveConn.Execute(SQLStr, lRecs&, adExecuteNoRecords)
'    End If
'
'    ArtikelRec.MoveNext
'Loop
'ArtikelRec.Close
'
'Call StopAnimation(Me)
'
'Call DefErrPop
'End Sub

Private Sub txtAuswahl_KeyDown(index As Integer, KeyCode As Integer, Shift As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("txtAuswahl_KeyDown")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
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
'Dim ind%
'
'tmrStart.Enabled = False
'
'If (StammdatenStart$ = "") Then StammdatenStart$ = "0006"   ' "0103"
'Call TabDisable
'ind% = Val(Left$(StammdatenStart$, 2))
'TxtInd% = Val(Mid$(StammdatenStart$, 3))
'tabStammdaten.Tab = ind%
'Call TabEnable(ind%)
'TxtInd% = 0
'
'Call DefErrPop
'End Sub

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
flxAltePreise.Visible = False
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
    flxAltePreise.Visible = False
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

flxAltePreise.Visible = False

If (index = 3) Then
    OrgAep# = xVal(txtStammdaten2(index).text)
ElseIf (index = 7) Then
    Dim CodeText$
    CodeText$ = HoleAltePreise
    If (CodeText <> "") Then
        Call AnzeigeAltePreise(CodeText$, index)
    End If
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
        If (txtStammdaten2(4).Visible) Then
            If (MessageBox("AVP neu kalkulieren?", vbQuestion Or vbYesNo Or vbDefaultButton1) = vbYes) Then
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
flxAltePreise.Visible = False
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
'            .Width = fmeSenkrecht(6).Left - .Left
            .Width = txtStammdaten7(2).Left + txtStammdaten7(2).Width + 450 - .Left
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

AktTab = -1
For i% = 0 To 7
    Call PaintTab(i)
Next i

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

AktTab = hTab
Call PaintTab(hTab)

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
    ElseIf (hTab% = 7) Then
        If (Me.Visible) Then flxStammdaten8(0).SetFocus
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
txtStammdaten3(17).text = String(6, "9")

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
    txtAuswahl(i%).text = String(IIf(i = 0, 100, 20), "X")
    txtAuswahl(i%).MaxLength = Len(txtAuswahl(i%).text)
Next i%

txtHeader(0).text = String(8, "X")
txtHeader(1).text = String(48, "X") '28
txtHeader(2).text = String(7, "X")  '7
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
txtHeader(1).Width = TextWidth(String(50, "X")) + 90    '32
txtHeader(2).Width = TextWidth(String(9, "X")) + 90 '7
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

cmdToolbar(1).Enabled = True
mnuBearbeitenInd(MENU_F2).Enabled = cmdToolbar(1).Enabled

cmdToolbar(2).Enabled = False
mnuBearbeitenInd(MENU_F3).Enabled = cmdToolbar(2).Enabled
cmdToolbar(3).Enabled = False
mnuBearbeitenInd(MENU_F4).Enabled = cmdToolbar(3).Enabled
cmdToolbar(4).Enabled = False
mnuBearbeitenInd(MENU_F5).Enabled = cmdToolbar(4).Enabled

cmdToolbar(5).Enabled = True
mnuBearbeitenInd(MENU_F6).Enabled = cmdToolbar(5).Enabled

cmdToolbar(6).Enabled = True
mnuBearbeitenInd(MENU_F7).Enabled = cmdToolbar(6).Enabled

cmdToolbar(7).Enabled = False
mnuBearbeitenInd(MENU_F8).Enabled = cmdToolbar(7).Enabled
cmdToolbar(8).Enabled = False
mnuBearbeitenInd(MENU_F9).Enabled = cmdToolbar(8).Enabled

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
cmdToolbar(MENU_SF9).Enabled = True
mnuBearbeitenInd(MENU_SF9).Enabled = cmdToolbar(MENU_SF9).Enabled

mnuBearbeitenZusatzInd(0).Enabled = False
mnuBearbeitenZusatzInd(1).Enabled = False
mnuLagerstand.Enabled = False
mnuAVP.Enabled = False
mnuArtikelInfo.Enabled = False
'mnuPackungen.Enabled = False

'For i% = 0 To 0
'    mnuDruckenInd(i%).Enabled = False
'Next i%
mnuReorg.Enabled = True


For i% = 0 To 7
    If (tabStammdaten.TabEnabled(i%)) Then
        tabStammdaten.Tab = i%
        Exit For
    End If
Next i%
tabStammdaten.Enabled = False

TabEnabled(0) = 0
Call TabDisable
picStammdatenBackLeer.Visible = True
'AktTab = 0
'For i = 0 To 6
'    Call PaintTab(i)
'Next i

On Error Resume Next
For Each c In Controls
    If (TypeOf c Is TextBox) Then
        c.text = ""
    ElseIf (TypeOf c Is CheckBox) Or (TypeOf c Is OptionButton) Then
        c.Value = 0
    ElseIf (TypeOf c Is MSFlexGrid) Then
        If (c.Container.Name <> "picBack") Then
            c.Rows = c.FixedRows
        End If
    End If
Next
On Error GoTo DefErr

Call InfoMain.ZeigeInfoBereich("", False)
Call opBereich.ZeigeInfoZusatz("")

For i% = 0 To (AnzLblHeader% - 1)
    lblHeader(i%).Visible = False
    lblHeaderWert(i%).Visible = False
Next i%

For i% = 0 To (AnzLblAuswahl% - 1)
    lblAuswahl(i%).Visible = True
    txtAuswahl(i%).Visible = True
Next i%
If (para.Newline) Then
    With picBack(0)
        .ForeColor = RGB(180, 180, 180) ' vbWhite
        .FillStyle = vbSolid
        .FillColor = vbWhite
        RoundRect .hdc, (txtAuswahl(0).Left - 60) / Screen.TwipsPerPixelX, (txtAuswahl(0).Top - 30) / Screen.TwipsPerPixelY, (txtAuswahl(0).Left + txtAuswahl(0).Width + 60) / Screen.TwipsPerPixelX, (txtAuswahl(0).Top + txtAuswahl(0).Height + 15) / Screen.TwipsPerPixelY, 10, 10
        .Refresh
    End With
End If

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

Call opToolbar.ShowToolbar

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
Dim SQLStr$
Dim sRec As New ADODB.Recordset

lAnz& = 0

For i% = 0 To (AnzLblAnzahl% - 1)
    lblAnzahl(i%).Visible = True
    lblAnzahlWert(i%).Visible = True
Next i%
If (StammdatenModus% = 0) Then
    
    lblAnzahl(0).Caption = "Artikelstamm"
    
'    FabsErrf% = ast.IndexCountRecords(0, FabsRecno&)
'    lAnz& = FabsRecno&
'    FabsErrf% = ast.IndexCountDeleted(0, FabsRecno&)
'    lAnz& = lAnz& - FabsRecno&
'    lblAnzahlWert(0).Caption = Format(lAnz&, "0")
'
'    FabsErrf% = ass.IndexCountRecords(0, FabsRecno&)
'    lAnz& = FabsRecno&
'    FabsErrf% = ass.IndexCountDeleted(0, FabsRecno&)
'    lAnz& = lAnz& - FabsRecno&
'    lblAnzahlWert(1).Caption = Format(lAnz&, "0")

    lblAnzahl(1).Visible = False
    lblAnzahlWert(1).Visible = False
    
'    lAnz = Artikel.AnzRec
    SQLStr = "SELECT COUNT(*) AS Anz FROM " + "Artikel"
    SQLStr = SQLStr + " WHERE LagerKz<>0"
    sRec.Open SQLStr, Artikel.ActiveConn
    If (sRec.RecordCount <> 0) Then
        lAnz& = sRec!anz
    End If
    sRec.Close
    lblAnzahlWert(0).Caption = Format(lAnz&, "0")
Else
    lblAnzahl(1).Visible = False
    lblAnzahlWert(1).Visible = False
    
    lblAnzahl(0).Caption = "Hilfstaxe"
    
'    FabsErrf% = hTaxe.IndexCountRecords(0, FabsRecno&)
'    lAnz& = FabsRecno&
'    FabsErrf% = hTaxe.IndexCountDeleted(0, FabsRecno&)
'    lAnz& = lAnz& - FabsRecno&
'    lblAnzahlWert(0).Caption = Format(lAnz&, "0")
    
    lAnz = Hilfstaxe.AnzRec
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
Dim c As Control
    
cmdToolbar(1).Enabled = True
If (StammdatenModus% = 0) Then
    cmdToolbar(1).Enabled = Not ((Asatz& > 0) And (MerkzettelAktiv = 0))
End If
mnuBearbeitenInd(MENU_F2).Enabled = cmdToolbar(1).Enabled

'cmdToolbar(2).Enabled = False
'mnuBearbeitenInd(MENU_F3).Enabled = cmdToolbar(2).Enabled
'cmdToolbar(3).Enabled = False
'mnuBearbeitenInd(MENU_F4).Enabled = cmdToolbar(3).Enabled

If (StammdatenModus% = 0) Then
    cmdToolbar(4).Enabled = Not (NeuerLief%) And (Asatz& > 0) And (MerkzettelAktiv = 0)
Else
    cmdToolbar(4).Enabled = Not (NeuerLief%) And (Hsatz& > 0)
End If
mnuBearbeitenInd(MENU_F5).Enabled = cmdToolbar(4).Enabled

cmdToolbar(5).Enabled = Not (NeuerLief%)
mnuBearbeitenInd(MENU_F6).Enabled = cmdToolbar(5).Enabled

cmdToolbar(6).Enabled = False
mnuBearbeitenInd(MENU_F7).Enabled = cmdToolbar(6).Enabled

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
cmdToolbar(MENU_SF9).Enabled = False
mnuBearbeitenInd(MENU_SF9).Enabled = cmdToolbar(MENU_SF9).Enabled

mnuBearbeitenZusatzInd(0).Enabled = (Asatz& > 0) And (Ssatz& > 0)
mnuBearbeitenZusatzInd(1).Enabled = (Asatz& > 0) And (Ssatz& > 0)
mnuLagerstand.Enabled = (Ssatz& > 0)
mnuAVP.Enabled = (Asatz& > 0)
mnuArtikelInfo.Enabled = (Asatz& > 0)
mnuPackungen.Enabled = (InStr(para.Benutz, "S") > 0)


'For i% = 3 To 9
'    mnuDruckenInd(i%).Enabled = False
'Next i%
mnuReorg.Enabled = False

'With tabStammdaten
'    .Enabled = True
'    .TabEnabled(2) = (Ssatz& > 0)
'    .TabEnabled(3) = (Ssatz& > 0)
'    .TabEnabled(4) = (Asatz& > 0)
'    .TabEnabled(5) = (Asatz& > 0)
'    .TabEnabled(6) = (Hsatz& > 0)
'    .TabEnabled(7) = (Ssatz& > 0) And VerfallDbOk
'    If (StammdatenModus% = 0) Then
'        .Tab = 1
'        .Tab = StartKarteiReiter%
'    Else
'        .Tab = 6
'    End If
'
'    TabEnabled(0) = True
'    AktTab = .Tab
'    For i = 0 To 7
'        TabEnabled(i + 1) = .TabEnabled(i)
'        Call PaintTab(i)
'    Next i
'    picStammdatenBackLeer.Visible = False
'End With


For i% = 0 To (AnzLblHeader% - 1)
    lblHeader(i%).Visible = True
    lblHeaderWert(i%).Visible = True
Next i%

For i% = 0 To (AnzLblAuswahl% - 1)
    lblAuswahl(i%).Visible = False
    txtAuswahl(i%).Visible = False
Next i%
If (para.Newline) Then
    With picBack(0)
    '    .FillColor = wpara.FarbeArbeit
        picBack(0).Line (0, 0)-(.Width, txtAuswahl(0).Top + txtAuswahl(0).Height + 30), wpara.FarbeArbeit, BF
    End With
End If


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
    With txtStammdaten3(7)
        If (Val(.text) = 0) Then
            .text = "1"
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

'For i% = 0 To 15
'    With txtStammdaten(i%)
'        If (.Locked) Then
'            .BackColor = lblStammdaten(0).BackColor
'        Else
'            .BackColor = vbWhite
'        End If
'    End With
'Next i%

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
If (Tsatz <= 0) Then
    For i% = 11 To 12
        lblStammdaten(i%).Visible = True
        txtStammdaten(i%).Visible = True
        txtStammdaten(i).Locked = False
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
    For i% = 0 To 3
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
Else
    For i% = 10 To 10
        lblStammdaten2(i%).Visible = False
        txtStammdaten2(i%).Visible = False
    Next i%
End If

txtStammdaten3(3).Enabled = (VerfallDbOk = 0)
txtStammdaten3(4).Enabled = (VerfallDbOk = 0)

With tabStammdaten
    For i% = 0 To (.Tabs - 1)
        .TabVisible(i%) = True
    Next i%
End With

With tabStammdaten
    .Enabled = True
    .TabEnabled(2) = (Ssatz& > 0)
    .TabEnabled(3) = (Ssatz& > 0)
    .TabEnabled(4) = (Asatz& > 0)
    .TabEnabled(5) = (Asatz& > 0)
    .TabEnabled(6) = (Hsatz& > 0)
    .TabEnabled(7) = (Ssatz& > 0) And VerfallDbOk
    If (StammdatenModus% = 0) Then
'        .Tab = 1
        .Tab = StartKarteiReiter%
        If (.TabEnabled(.Tab) = False) Then
            .Tab = 1
        End If
    Else
        .Tab = 6
    End If

    TabEnabled(0) = True
    AktTab = .Tab
    For i = 0 To 7
        TabEnabled(i + 1) = .TabEnabled(i)
'        Call PaintTab(i)
    Next i
    Call picTab_Click((AktTab))
    picStammdatenBackLeer.Visible = False
End With

With tabStammdaten
    For i% = 0 To (.Tabs - 1)
        .TabVisible(i%) = .TabEnabled(i%)
    Next i%
End With

'''
'On Error Resume Next
'For Each c In Controls
'    If (c.tag <> "0") Then
'        If (c.Container.Name = picStammdatenBack(0).Name) Then
'            If (TypeOf c Is TextBox) Or (TypeOf c Is ComboBox) Then
''                If (TypeOf c Is ComboBox) Then
''                    Call wpara.ControlBorderless(c)
''                ElseIf (c.Appearance = 1) Then
''                    Call wpara.ControlBorderless(c, 2, 2)
''                Else
''                    Call wpara.ControlBorderless(c, 1, 1)
''                End If
'
'                    With c.Container
'                        .ForeColor = RGB(180, 180, 180) ' vbWhite
'                        .FillStyle = vbSolid
'                        .FillColor = c.BackColor
'
'                        RoundRect .hdc, (c.Left - 60) / Screen.TwipsPerPixelX, (c.Top - 30) / Screen.TwipsPerPixelY, (c.Left + c.Width + 60) / Screen.TwipsPerPixelX, (c.Top + c.Height + 15) / Screen.TwipsPerPixelY, 10, 10
'                    End With
'            End If
'        End If
'    End If
'Next
'On Error GoTo DefErr
'''

Call opToolbar.ShowToolbar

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
If (StammdatenListe$ = "P") Then
    Call PermanentInventur
    Unload Me
ElseIf (StammdatenListe$ = "LB") Then
    MySendKeys "+{F4}", True
ElseIf (StammdatenListe$ = "M") Then
    MySendKeys "%DM", True
ElseIf (StammdatenListe$ = "REORG") Then
    Unload Me
ElseIf (StammdatenListe$ <> "") Then
    MySendKeys "%DDA", True
ElseIf (AufrufMitLief%) Then
    StammdatenPzn$ = OrgStammdatenPzn$
    
    txtAuswahl(0).text = StammdatenPzn$
    cmdOk(0).Value = True
Else
    Call ShowPopupMenu(0)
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
        If (MessageBox("AVP neu kalkulieren?", vbQuestion Or vbYesNo Or vbDefaultButton1) = vbYes) Then
            Call AvpKalkTabelle(cboStammdaten2(1).text)
        End If
        OrgPk% = cboStammdaten2(1).ListIndex
    End If
    
'    If (MerkzettelAktiv) Then
'        MsgErg% = MessageBox("Artikel aus dem Merkzettel in den Lagerdaten speichern ?", vbYesNo Or vbDefaultButton2)
'    Else
        MsgErg% = MessageBox("Änderungen speichern ?", vbYesNo Or vbDefaultButton2)
'    End If
    If (MsgErg% = vbYes) Then
        If (StatistikEditAktiv%) Then
            MsgErg% = MessageBox("Achtung: Damit werden auch die geänderten Statistikdaten gespeichert!" + vbCrLf + "Speicherung durchführen?", vbYesNo Or vbDefaultButton2)
        End If
    End If
    If (MsgErg% = vbYes) Then
        If (LagerCheck = 0) Then
            ret = 0
        ElseIf (StammdatenSpeichern% = 0) Then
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

'Sub ArtikelLöschen(LöschPzn$, Optional LöschModus% = 15)
''DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
'Call DefErrFnc("ArtikelLöschen")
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
'Dim i%, lm%, ldat%
'Dim NewMatch$, NewEan$, sKurz$, hPzn$, sDebug$, txt$, h$, h2$
'Dim AbLieferDatum As Date
'Dim MatchArt As clsMatchArtikel
'Dim MatchHilfsTaxe As clsMatchHilfsTaxe
'
'If (LöschModus% = 15) Then
'    With ast
'        .kurz = Left$(Trim(txtHeader(1).text) + Space$(50), Len(.kurz))
'        .meng = Right$(Space$(50) + Trim(txtHeader(2).text), Len(.meng))
'        .meh = Left$(Trim(txtHeader(3).text) + Space$(50), Len(.meh))
'        .KurzNeu = Trim(txtHeader(1).text)
'        .MengNeu = Trim(txtHeader(2).text)
'    End With
'    txt$ = ast.KurzNeu + ast.MengNeu + " " + ast.meh
'    If (MessageBox("'" + txt + "' löschen ?", vbYesNo Or vbDefaultButton2 Or vbQuestion) <> vbYes) Then
'        Call DefErrPop: Exit Sub
'    End If
'End If
'
'txt$ = Space$(36)
''FabsErrf% = ast.IndexSearch(0, LöschPzn$, FabsRecno&)
''If (FabsErrf% = 0) Then
''    ast.GetRecord (FabsRecno& + 1)
''    txt$ = ast.kurz + ast.meng + " " + ast.meh
''End If
''SQLStr$ = "SELECT * FROM Artikel WHERE PZN = " + LöschPzn
''FabsErrf = Artikel.OpenRecordset(ArtikelRec, SQLStr)
''ArtikelRec.Close
''If (FabsErrf = 0) Then
''    txt$ = ast.kurz + ast.meng + " " + ast.meh
''End If
'
'If (StammdatenModus% = 0) Then
'    If (LöschModus% And 1) Then
'        If (Artikel.SqlServerDB) Then
'            SQLStr$ = "DELETE ARTIKEL WHERE Pzn=" + LöschPzn
'            Call Artikel.ActiveConn.Execute(SQLStr, lRecs, adExecuteNoRecords)
'            SQLStr$ = "DELETE ABGABEN WHERE Pzn=" + LöschPzn
'            Call Artikel.ActiveConn.Execute(SQLStr, lRecs, adExecuteNoRecords)
'            SQLStr$ = "DELETE Lieferungen WHERE Pzn=" + LöschPzn
'            Call Artikel.ActiveConn.Execute(SQLStr, lRecs, adExecuteNoRecords)
'        Else
'            SQLStr$ = "DELETE * FROM ARTIKEL WHERE Pzn=" + LöschPzn
'            Call Artikel.ActiveConn.Execute(SQLStr, lRecs, adExecuteNoRecords)
'            SQLStr$ = "DELETE * FROM ABGABEN WHERE Pzn=" + LöschPzn
'            Call Artikel.ActiveConn.Execute(SQLStr, lRecs, adExecuteNoRecords)
'            SQLStr$ = "DELETE * FROM Lieferungen WHERE Pzn=" + LöschPzn
'            Call Artikel.ActiveConn.Execute(SQLStr, lRecs, adExecuteNoRecords)
'        End If
'    Else
'        SQLStr = "UPDATE Artikel SET"
'        SQLStr = SQLStr + " LagerKz=" + CStr(0)
'        SQLStr = SQLStr + ", Poslag=" + CStr(0)
'        SQLStr = SQLStr + ", OptBM=" + uFormat(0, "0.0")
'        SQLStr = SQLStr + ", Lief=" + CStr(0)
'        SQLStr = SQLStr + ", BM=" + CStr(0)
'        SQLStr = SQLStr + ", MM=" + CStr(0)
'        SQLStr = SQLStr + ", vBM=" + CStr(0)
'        SQLStr = SQLStr + ", vMM=" + CStr(0)
'        SQLStr = SQLStr + ", halt='" + SqlString(Space(Len(ass.halt))) + "'"
'
'        h = "01.01.1980"
'        SQLStr = SQLStr + ", LetztLieferDatum='" + h + "'"
'
'        SQLStr = SQLStr + ", LetztLieferMenge=" + CStr(0)
'
'        h = "01.01.1980"
'        SQLStr = SQLStr + ", AblaufDatum1='" + h + "'"
'
'        h = "01.01.1980"
'        SQLStr = SQLStr + ", AblaufDatum2='" + h + "'"
'
'        SQLStr = SQLStr + ", Lag=" + CStr(0)
'        SQLStr = SQLStr + ", pp='" + SqlString(Space(Len(ass.pp))) + "'"
'        SQLStr = SQLStr + ", Ean='" + SqlString(Space(Len(ass.ean))) + "'"
'
'        h = sDate(ass.anlage)
'        If (h = "") Then
'            h = "01.01.1980"
'        Else
'            h = Left(h, 2) + "." + Mid(h, 3, 2) + "." + "20" + Right(h, 2)
'        End If
'        SQLStr = SQLStr + ", AnlageDatum='" + h + "'"
'
'        SQLStr = SQLStr + ", TaraPlatz=" + CStr(0)
'        SQLStr = SQLStr + ", TaraLager=" + CStr(0)
'        SQLStr = SQLStr + ", TaraMM=" + CStr(0)
'        SQLStr = SQLStr + ", FilialePlatz=" + CStr(0)
'        SQLStr = SQLStr + ", FilialeLager=" + CStr(0)
'        SQLStr = SQLStr + ", FilialeMM=" + CStr(0)
'        SQLStr = SQLStr + ", Pk=" + CStr(0)
'        SQLStr = SQLStr + ", LagerBew='" + SqlString(Space(Len(ass.lagbew))) + "'"
'        SQLStr = SQLStr + ", Lac2='" + SqlString(Space(Len(ass.Lac2))) + "'"
'        SQLStr = SQLStr + ", RowaÜberlagerKz='" + SqlString(Space(Len(ass.RowaUeberLagerKz))) + "'"
'
'        For i = 1 To 4
'            SQLStr = SQLStr + ", TaraEinzelPlatz" + CStr(i) + "=" + CStr(0)
'            SQLStr = SQLStr + ", TaraEinzelLager" + CStr(i) + "=" + CStr(0)
'            SQLStr = SQLStr + ", TaraEinzelMM" + CStr(i) + "=" + CStr(0)
'        Next i
'
'        SQLStr = SQLStr + " WHERE Pzn=" + LöschPzn$
'        Call Artikel.ActiveConn.Execute(SQLStr, lRecs&, adExecuteNoRecords)
'    End If
'
''    If (LöschModus% And 1) Then
''        Set MatchArt = New clsMatchArtikel
''        Call MatchArt.InitMatch
''
''        FabsErrf% = ast.IndexSearch(0, LöschPzn$, FabsRecno&)
''        If (FabsErrf% = 0) Then
''            Asatz& = FabsRecno&
''            ast.GetRecord (FabsRecno& + 1)
''            txt$ = ast.kurz + ast.meng + " " + ast.meh
''
''            FabsErrf% = ast.IndexDelete(0, Asatz&, LöschPzn$, FabsRecno&)
''            If (FabsErrf% = 0) Then
''                sKurz$ = ast.kurz + ast.meng + ast.meh
''                If (para.Land = "D") Then
''                    sKurz$ = sKurz$ + vbTab + ast.Vnr
''                End If
''                NewMatch$ = MatchArt.MakeMatchCode(sKurz$, 2)
''                h2$ = Mid$(NewMatch, 11, 3)
''                Call CharToOem(NewMatch$, NewMatch$)
''                If (para.Land = "D") Then
''                    Mid$(NewMatch$, 11, 3) = h2$
''                End If
''
''                FabsErrf% = ast.IndexDelete(1, Asatz&, NewMatch$, FabsRecno&)
''            End If
''            If (FabsErrf% = 0) Then
''                If (para.Land = "A") Then
''                    sKurz$ = Left$(ast.kurz, 10)
''                    NewMatch$ = MatchArt.MakeMatchCode(sKurz$, 1)
''                    Call CharToOem(NewMatch$, NewMatch$)
''                    NewMatch$ = Left$(NewMatch$ + Space$(6), 6) + MatchArt.MakeVnum(ast.Vnr)
''
''                    FabsErrf% = ast.IndexDelete(2, Asatz&, NewMatch$, FabsRecno&)
''                End If
''            End If
''
''            If (FabsErrf% <> 0) Then
''                sDebug$ = "Löschen nicht durchführbar! Bitte Artikeldaten reorganisieren!"
''                Call MessageBox(sDebug$, vbOKOnly Or vbCritical)
''                Call DefErrPop: Exit Sub
''            End If
''
''            Call ast.DeleteRecord(Asatz& + 1)
''        End If
''    End If
''
''    If (LöschModus% And 2) Then
''        FabsErrf% = ass.IndexSearch(0, LöschPzn$, FabsRecno&)
''        If (FabsErrf% = 0) Then
''            Ssatz& = FabsRecno&
''            ass.GetRecord (FabsRecno& + 1)
''
''            If (MessageBox("Lieferdaten der letzten 12 Monate in den Merkzettel stellen?", vbQuestion Or vbYesNo Or vbDefaultButton1) = vbYes) Then
''                AbLieferDatum = Format(Now, "DD.MM") + "." + Format(Year(Now) - 1, "0000")
''                For i% = 0 To 4
''                    ldat% = ass.lldat(i%)
''                    If (ldat% > 0) Then
''                        h2$ = sDate(ldat%)
''                        If (DateDiff("d", AbLieferDatum, Left$(h2$, 2) + "." + Mid$(h2$, 3, 2) + ".20" + Mid$(h2$, 5, 2)) >= 0) Then
''                            lm% = ass.llrm(i%) + ass.llnm(i%)
''                            If (lm% > 0) Then
''                                Call InsertArtikelInMerkzettel(LöschPzn$, txt$, ldat%, ldat%, ass.llief(i%), lm%)
''                            End If
''                        End If
''                    End If
''                Next i%
''            End If
''
''            Call SpeicherLagerBewegung(LöschPzn$, ass.poslag, 0, 0)
''
''            FabsErrf% = ass.IndexDelete(0, Ssatz&, LöschPzn$, FabsRecno&)
''            If (FabsErrf% = 0) Then
''                NewEan$ = CheckEan$(ass.ean)
''                FabsErrf% = ass.IndexDelete(1, Ssatz&, NewEan$, FabsRecno&)
''            End If
''
''            If (FabsErrf% <> 0) Then
''                sDebug$ = "Löschen nicht durchführbar! Bitte Statistikdaten reorganisieren!"
''                Call MessageBox(sDebug$, vbOKOnly Or vbCritical)
''                Call DefErrPop: Exit Sub
''            End If
''
''            Call ass.DeleteRecord(Ssatz& + 1)
''        End If
''    End If
'Else
'    If (Val(LöschPzn$) = 0) Then
'        If (Artikel.SqlServerDB) Then
'            SQLStr$ = "DELETE ARTIKEL WHERE Id=" + CStr(Hsatz)
'        Else
'            SQLStr$ = "DELETE * FROM ARTIKEL WHERE Id=" + CStr(Hsatz)
'        End If
'    Else
'        If (Artikel.SqlServerDB) Then
'            SQLStr$ = "DELETE ARTIKEL WHERE Pzn=" + LöschPzn
'        Else
'            SQLStr$ = "DELETE * FROM ARTIKEL WHERE Pzn=" + LöschPzn
'        End If
'    End If
'    Call Hilfstaxe.ActiveConn.Execute(SQLStr, lRecs, adExecuteNoRecords)
'
''    Set MatchHilfsTaxe = New clsMatchHilfsTaxe
''    Call MatchHilfsTaxe.InitMatch
''
''    hPzn$ = LöschPzn$
''    If (Trim(hPzn$) = "") Then
''        hPzn$ = Trim(txtHeader(0).text)
''    End If
''    If (Trim(hPzn$) = "") Then
''        hPzn$ = Space$(7)
''    End If
''
''    If (Trim(hPzn$) = "") Then
''        FabsErrf% = 0
''        FabsRecno = Hsatz&
''    Else
''        FabsErrf% = hTaxe.IndexSearch(0, hPzn$, FabsRecno&)
''    End If
''
''    If (FabsErrf% = 0) Then
''        Hsatz& = FabsRecno&
''        hTaxe.GetRecord (FabsRecno& + 1)
''
''        FabsErrf% = hTaxe.IndexDelete(0, Hsatz&, hPzn$, FabsRecno&)
''        If (FabsErrf% = 0) Then
''            sKurz$ = hTaxe.kurz '+ ast.meng + ast.meh
''            NewMatch$ = MatchHilfsTaxe.MakeMatchCode(sKurz$, 2)
''            Call CharToOem(NewMatch$, NewMatch$)
''            FabsErrf% = hTaxe.IndexDelete(1, Hsatz&, NewMatch$, FabsRecno&)
''        End If
''
''        If (FabsErrf% <> 0) Then
''            sDebug$ = "Löschen nicht durchführbar! Bitte Hilfstaxe reorganisieren!"
''            Call MessageBox(sDebug$, vbOKOnly Or vbCritical)
''            Call DefErrPop: Exit Sub
''        End If
''
''        Call hTaxe.DeleteRecord(Hsatz& + 1)
''    End If
'End If
'
'If (LöschModus% = 15) Then
'    Call EnableAuswahl
'End If
'
'Call DefErrPop
'End Sub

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
'Set MerkzettelDAORec = MerkzettelDB.OpenRecordset("Merkzettel", dbOpenTable)
'MerkzettelDAORec.index = "Pzn"
'
'MerkzettelDAORec.AddNew
'
'MerkzettelDAORec!pzn = pzn$
'MerkzettelDAORec!txt = text$
'MerkzettelDAORec!BestellDatum = MakeDateStr$(DAT%)
'MerkzettelDAORec!LieferDatum = MakeDateStr$(dt%)
'MerkzettelDAORec!Lief = Lief%
'MerkzettelDAORec!lm = lm%
'MerkzettelDAORec!loesch = 0
'
'MerkzettelDAORec.Update
'
''BESORGT.pzn = pzn$
''BESORGT.Flag = " "
''BESORGT.text = text$
''BESORGT.f1 = " "
''BESORGT.dat = dat%
''BESORGT.Leer = String$(4, 0)
''BESORGT.f2 = " "
''BESORGT.dt = dt%
''BESORGT.Leer1 = String$(4, 0)
''BESORGT.lief = lief%
''BESORGT.lm = lm%
''BESORGT.rest = Chr$(13) + Chr$(10)
''
''If (para.Land = "A") Then
''    BESORGT.SatzLock (1)
''    BESORGT.GetRecord (1)
''    MzMax& = FNSATZ&(BESORGT.erstmax)
''
''    MzMax& = MzMax& + 1
''    If (MzMax& > 65535) Then MzMax& = 65535
''    BESORGT.PutRecord (MzMax& + 1)
''
''    BESORGT.erstmax = fnint%(MzMax&)
''    BESORGT.erstdruck = "*"
''    BESORGT.PutRecord (1)
''    BESORGT.SatzUnLock (1)
''Else
''    match$ = Left$(BESORGT.text, 6) + BESORGT.pzn + MKDate(BESORGT.dat)
''
''    'CHR$(0) und \ ersetzen durch Space
''    For i% = 1 To Len(match$)
''        ch$ = Mid$(match$, i%, 1)
''        If (ch$ = Chr$(0)) Or (ch$ = "\") Then Mid$(match$, i%, 1) = " "
''    Next i%
''
''    FabsErrf% = BESORGT.IndexInsert(0, BESORGT.pzn, FabsRecno&)
''    xrec! = FabsRecno&
''
''    FabsErrf% = BESORGT.IndexInsert(1, match$, FabsRecno&)
''    xrec1! = FabsRecno&
''
''    If (xrec! <> xrec1!) Then
''        Call MsgBox("Unterschiedliche Records im Merkzettel!", vbOKOnly Or vbCritical, "FABSP")
''    End If
''
''    satz! = xrec!
''
''    BESORGT.PutRecord (satz! + 1)
''
''    BESORGT.SatzLock (1)
''    BESORGT.GetRecord (1)
''    'LockError! = 0
''    'MzMax& = FNSATZ%(CVI%(Left$(StammlosFix$, 2)))
''    MzMax& = FNSATZ&(BESORGT.erstmax)
''    If (xrec! > MzMax&) Then
''        MzMax& = xrec!
''        If (MzMax& > 65535) Then MzMax& = 65535
''        BESORGT.erstmax = fnint%(MzMax&)
''    '    StammlosFix$ = MKI$(fnint%(MzMax&)) + "*" + Mid$(StammlosFix$, 4)
''        BESORGT.PutRecord (1)
''    End If
''    BESORGT.SatzUnLock (1)
''End If
'
'Call DefErrPop
'End Sub

'Sub HoleArtikelAusMerkzettel()
''DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
'Call DefErrFnc("HoleArtikelAusMerkzettel")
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
'Dim i%, j%, l%, ind%, iAnz%, iLm%, iSum%, iDt%, iLief%, iVal%(3), xAktiv%, iBound%, menge%
'Dim AltRecno&
'Dim satz!, dBm!
'Dim h$, h2$, AltKey$, match$, ch$, ArtName$, ArtMenge$, ArtMeh$, bText$
'
'Set MerkzettelDAORec = MerkzettelDB.OpenRecordset("Merkzettel", dbOpenTable)
'MerkzettelDAORec.index = "Pzn"
'
'MerkzettelDAORec.Seek "=", StammdatenPzn$
'If (MerkzettelDAORec.NoMatch) Then
'    Call DefErrPop: Exit Sub
'End If
'
'With lstMerkzettel
'    .Clear
'    Do
'        If (MerkzettelDAORec!pzn <> StammdatenPzn$) Then
'            Exit Do
'        End If
'
'        If (Trim(txtHeader(1).text) = "") Then
'            bText$ = MerkzettelDAORec!txt
'            If (StammdatenPzn$ = "9999999") Then
'                h$ = RTrim$(bText$)
'                Call OemToChar(h$, h$)
'                ArtName$ = h$
'                ArtMenge$ = ""
'                ArtMeh$ = ""
'            Else
'                h$ = RTrim(Left$(bText$, 34))
'                Call OemToChar(h$, h$)
'                l% = Len(h$)
'                xAktiv% = False
'                For j% = l% To 2 Step -1
'                    h2$ = Mid$(h$, j%, 1)
'                    If (h2$ = " ") Then Exit For
'                    If (xAktiv%) And (InStr("0123456789", h2$) <= 0) Then Exit For
'                    If (InStr("xX", h2$) > 0) Then xAktiv% = True
'                Next j%
'                If (j% > 2) Then
'                    ArtName$ = Left$(h$, j%)
'                    ArtMenge$ = Mid$(h$, j% + 1)
'                Else
'                    ArtName$ = h$
'                    ArtMenge$ = ""
'                End If
'                ArtMeh$ = Mid$(bText$, 35)
'            End If
'            txtHeader(1).text = ArtName$
'            txtHeader(2).text = ArtMenge$
'            txtHeader(3).text = ArtMeh$
'        End If
'
'        iLm% = MerkzettelDAORec!lm
'        h2$ = Format(MerkzettelDAORec!LieferDatum, "DDMMYY")
'        h$ = "1" + vbTab + Format(iDate(h2$), "00000")
'        h$ = h$ + vbTab + Format(iLm%, "0") + vbTab + Format(MerkzettelDAORec!Lief, "0") + vbTab
'        .AddItem h$
'
'        iBound% = UBound(MerkzettelBookmarks()) + 1
'        ReDim Preserve MerkzettelBookmarks(iBound%)
'        MerkzettelBookmarks(iBound%) = MerkzettelDAORec.Bookmark
'
'        MerkzettelDAORec.MoveNext
'        If (MerkzettelDAORec.EOF) Then
'            Exit Do
'        End If
'    Loop
'
'    iSum% = 0
'    iDt% = 0
'    iLm% = 0
'    iLief% = 0
'    menge% = 0
'    iAnz% = .ListCount
'    For i% = 1 To .ListCount
'        h$ = .List(i% - 1)
'        For j% = 1 To 4
'            ind% = InStr(h$, vbTab)
'            iVal%(j% - 1) = Val(Left$(h$, ind% - 1))
'            h$ = Mid$(h$, ind% + 1)
'        Next j%
'
'        iLm% = iVal%(2)
'        If (iLm% <> 0) Then
'            If (i% > 1) Then
'                With flxStammdaten4(1)
'                    If (iDt% <> iVal%(1)) Then
'                        h$ = sDate(iDt%) + vbTab + Format(menge%, "0")
'                        menge% = 0
'                        .RemoveItem (.Rows - 1)
'                        .AddItem h$, 1
'                    End If
'                End With
'            End If
'
'
'            With flxStammdaten4(2)
'                If (iDt% = iVal%(1)) And (iLief% = iVal%(3)) Then
'                    iLm% = iLm% + Val(.TextMatrix(1, 2))
'                    .TextMatrix(1, 2) = Format(iLm%, "0")
'                Else
'                    h2$ = ""
'                    If (LieferantenDbOk) Then
'                        h = ""
'                        SQLStr$ = "SELECT * FROM Lieferanten WHERE LiefNr =" + Str$(iVal%(3))
'                        LieferantenRec.Open SQLStr, Lieferanten.ActiveConn
'                        If (LieferantenRec.RecordCount <> 0) Then
'                            h$ = CheckNullStr(LieferantenRec!kurz)
'                        End If
'                        LieferantenRec.Close
'                    Else
'                        Call lif.GetRecord(iVal%(3) + 1)
'                        h$ = lif.kurz
'                    End If
'                    h$ = Trim$(h$)
'                    If (h$ <> "") Then
'                        If (Asc(Left$(h$, 1)) >= 32) Then
'                            h$ = h$ + " (" + Mid$(Str$(iVal%(3)), 2) + ")"
'                            h2$ = h$
'                        End If
'                    End If
'
'                    h$ = sDate(iVal%(1))
'                    h$ = h$ + vbTab + h2$
'                    h$ = h$ + vbTab + Format(iVal%(2), "0") + vbTab + "0"
'
'                    .RemoveItem (.Rows - 1)
'                    .AddItem h$, 1
'                End If
'            End With
'
'            iDt% = iVal%(1)
'            iLm% = iVal%(2)
'            iLief% = iVal%(3)
'            menge% = menge% + iLm%
'            iSum% = iSum% + iLm%
'        End If
'    Next i%
'
'    If (iSum% > 0) Then
'        'Ermitteln einer Bestellstaffel
'        dBm! = iSum% / .ListCount
'        ind% = 1
'        For i% = 1 To 9
'            If (dBm! >= para.bbm(i%)) And (dBm! <= para.bbm(i% + 1)) Then
'                ind% = i%
'                Exit For
'            End If
'        Next i%
'
'        txtStammdaten3(7).text = Format(para.bbm(ind%), "0")
'        txtStammdaten3(8).text = Format(para.mm(ind%), "0")
'    End If
'
'    h$ = "0" ' Format(iLief%, "0")
'    txtStammdaten3(12).text = h$
'    ind% = 0
'    With cboStammdaten3(1)
'        h$ = "(" + h$ + ")"
'        For i% = 0 To (.ListCount - 1)
'            If (InStr(.List(i%), h$) > 0) Then
'                ind% = i%
'                Exit For
'            End If
'        Next i%
'        .ListIndex = ind%
'    End With
'
'End With
'
'EditAktiv% = True
'
'Call DefErrPop
'End Sub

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

'Set MerkzettelDAORec = MerkzettelDB.OpenRecordset("Merkzettel", dbOpenTable)
'MerkzettelDAORec.index = "Pzn"

Erst% = True
With lstMerkzettel
    For i% = 1 To .ListCount
'        MerkzettelDAORec.Bookmark = MerkzettelBookmarks(i%)
'
'        If (Erst%) Then
'            MERKZETTEL_LISTE% = FreeFile
'            Open "AusMerkz.DAT" For Append As #MERKZETTEL_LISTE%
'            h$ = MerkzettelDAORec!pzn + Format(Now, "DDMMYY")
'            Print #MERKZETTEL_LISTE%, h$
'            Close #MERKZETTEL_LISTE%
'            Erst% = 0
'        End If
'
'        MerkzettelDAORec.Delete
        

        MERKZETTEL_LISTE% = FreeFile
        Open "AusMerkz.DAT" For Append As #MERKZETTEL_LISTE%
        h$ = .List(i - 1) + Format(Now, "DDMMYY")
        Print #MERKZETTEL_LISTE%, h$
        Close #MERKZETTEL_LISTE%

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

Function fnint%(ByVal X!)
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
fnint% = Int(X! + (X! > 32767) * 65536)
Call DefErrPop
End Function

Function FNSATZ&(X%)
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
FNSATZ& = X% - (X% < 0) * 65536!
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

For i% = 1 To 4
    Load cmdDatei(i%)
Next i%

For i% = 0 To 4
    cmdDatei(i%).Top = 0
    cmdDatei(i%).Left = i% * 900
    cmdDatei(i%).Visible = True
    cmdDatei(i%).ZOrder 1
Next i%

cmdDatei(0).Caption = "&A"
cmdDatei(1).Caption = "&H"
cmdDatei(2).Caption = "&M"
cmdDatei(3).Caption = "&S"
cmdDatei(4).Caption = "&B"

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
            Call MessageBox("Bitte ein gültiges Datum eingeben!", vbCritical)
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
Dim ok%, X%, dd%, mm%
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
                X% = InStr(h$, " ")
                If (X% > 0) Then Mid$(h$, X%, 1) = "0"
            Loop While X% > 0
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
            Call MessageBox("Bitte ein gültiges Datum eingeben!", vbCritical)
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
Dim TaxeRec2 As New ADODB.Recordset
    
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
            SQLStr$ = SQLStr$ + " and Menge = '" + TaxeRec!menge + "' and Einheit = '" + TaxeRec!einheit + "'"
'            SQLStr$ = SQLStr$ + " and Festbetrag = " + Str$(TaxeRec!FestBetrag)
            SQLStr$ = SQLStr$ + " ORDER BY VK"
'            Set TaxeRec2 = TaxeDB.OpenRecordset(SQLStr$)
            On Error Resume Next
            TaxeRec2.Close
            Err.Clear
            On Error GoTo DefErr
            TaxeRec2.Open SQLStr, taxeAdoDB.ActiveConn
            If Not (TaxeRec2.EOF) Then
                TaxeRec2.MoveLast
                If (TaxeRec2.RecordCount > 1) Then
                    cmdToolbar(MENU_SF8).Enabled = True
                End If
            End If
        End If
        mnuBearbeitenInd(MENU_SF8).Enabled = cmdToolbar(MENU_SF8).Enabled
        Call opToolbar.ShowToolbar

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
        Call opToolbar.ShowToolbar
    End If
Else
    For i% = MENU_SF8 To MENU_SF8
        cmdToolbar(i%).Enabled = False
        mnuBearbeitenInd(i%).Enabled = cmdToolbar(i%).Enabled
    Next i%
    Call opToolbar.ShowToolbar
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
Dim i%, j%, ind%, lInd%, rInd%, EditRow%, EditCol%, aRow%, m%, aMeng%, iLief%, IstBesorger%
Dim EditModi%(7), FmeInd%, iUbound%, iSum%
Dim GesAnz&, lVal&
Dim aZr!, zr!
Dim h$, h2$, sDatum$
Dim iFlex As MSFlexGrid
            
EditRow% = EditObj.row
EditCol% = EditObj.col

If (EditObj.Name = flxStammdaten2(0).Name) Then
    FmeInd% = 1
    
    EditModi(0) = EDIT_DATUM
    EditModi(1) = EDIT_LIEF
    EditModi(2) = EDIT_GANZ
    EditModi(3) = EDIT_GANZ
    EditModi(4) = EDIT_GANZ
    EditModi(5) = EDIT_NNEK_TYP
    EditModi(6) = EDIT_KOMMA
    EditModi(7) = EDIT_ALLES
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
    If (EditObj.index = 0) Then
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
    If (EditObj.index = 1) And (EditCol = 2) Then
'        If (EditObj.TextMatrix(0, 2) = "Automat") Then
'            Call DefErrPop: Exit Sub
'        End If
    End If
    
    FmeInd% = 5
    EditModi(0) = EDIT_GANZ
    EditModi(1) = EDIT_GANZ
    EditModi(2) = EDIT_GANZ
    EditModi(3) = EDIT_GANZ
    EditModi(4) = EDIT_GANZ
ElseIf (EditObj.Name = flxStammdaten8(0).Name) Then
    With EditObj
        If (.TextMatrix(.row, 1) = "(neu)") Then
            sDatum$ = ""
            Do
                sDatum$ = Trim(MyInputBox("Neues Verfalldatum (MMJJ):", "Verfalldaten", sDatum$))
                If (sDatum$ = "") Then
                    Call DefErrPop: Exit Sub
                End If
                
                If (Len(sDatum$) < 6) Then
                    sDatum$ = "01" + Right$("0000" + sDatum$, 4)
                End If
                
                If (iDate(sDatum$) > 0) Then
                    If (Val(Mid(sDatum, 5, 2)) < 50) Then
                        EditAktiv = True
                        VerfallEditAktiv = True
                        Exit Do
                    End If
                End If
            Loop
            
            .TextMatrix(.row, 1) = Mid$(sDatum, 3)
            .AddItem vbTab + "(neu)"
            
            Call DefErrPop: Exit Sub
            
    '        LoeschBisDatum = MakeDateStr(iDate(sDatum$))
        End If
    End With
    
    FmeInd% = 7
    EditModi(3) = EDIT_GANZ_NEGATIV
End If

EditModus = 19  'EDIT_GANZ_NEGATIV
If (FmeInd% <> 5) Then
    EditModus% = EditModi%(EditCol%)
End If

With EditObj
    aRow% = .row
    .row = 0
    .CellFontBold = True
    .row = aRow%
End With

Load frmEdit
With frmEdit
    .Left = picBack(0).Left '+ tabStammdaten.Left
    .Left = .Left + picStammdatenBack(FmeInd%).Left
    .Left = .Left + EditObj.Left + EditObj.ColPos(EditCol%) '+ 45
    .Left = .Left + Left + wpara.FrmBorderHeight
    
    .Top = picBack(0).Top '+ tabStammdaten.Top
    .Top = .Top + picStammdatenBack(FmeInd%).Top
    If (EditModus% >= EDIT_LIEF) Then
        .Top = .Top + EditObj.Top + EditObj.RowHeight(0)
    Else
        .Top = .Top + EditObj.Top + EditObj.RowHeight(0) + EditObj.RowHeight(1) * (EditRow% - EditObj.TopRow)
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
    
        .Left = picBack(0).Left '+ tabStammdaten.Left
        .Left = .Left + picStammdatenBack(FmeInd%).Left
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
                With EditObj
                    .TextMatrix(EditRow%, EditCol%) = EditTxt$
                
                    If (EditCol >= 2) Then
                        iSum = 0
                        For i% = 2 To (.Cols - 1)
                            iSum = iSum + xVal(.TextMatrix(.row, i%))
                        Next i%
                        .TextMatrix(.row, 1) = CStr(iSum)
                    End If
                End With
                
                flxStammdaten3(1).TextMatrix(EditRow%, EditCol%) = EditTxt$
            End If
''''''''''
            lVal = xVal(EditTxt)
            If (EditRow = 1) And (lVal > 0) Then
                With EditObj
                    If (xVal(.TextMatrix(2, EditCol)) = 0) And (xVal(.TextMatrix(3, EditCol)) = 0) Then
                            
                        With flxStammdaten6(0)
                            GesAnz = Val(.TextMatrix(3, 1))
                        End With
                        With flxStammdaten6(1)
                            For j% = 1 To (.Cols - 1)
                                GesAnz = GesAnz + Val(.TextMatrix(3, j))
                            Next
                        End With
                        GesAnz = xVal(txtStammdaten3(13).text) - GesAnz
                        If (lVal > GesAnz) Then
                            .TextMatrix(3, EditCol) = CStr(GesAnz)
                        Else
                            .TextMatrix(3, EditCol) = CStr(lVal)
                        End If
                    End If
                    
                    If (lVal = 1) Then
                        lVal = 0
                    Else
                        lVal = Int(lVal / 4# + 0.9)
                    End If
                    .TextMatrix(2, EditCol) = CStr(lVal)
                End With
            End If

'''''''''
        ElseIf (EditObj.Name = flxStammdaten8(0).Name) Then
            VerfallEditAktiv = True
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
        MySendKeys "{TAB}", True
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
    .ColWidth(1) = TextWidth(String(45, "X"))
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
        .Top = .Top + picStammdatenBack(0).Top
        .Top = .Top + txtStammdaten(AktIndex%).Top + txtStammdaten(AktIndex%).Height + 90
        
        .Left = picBack(0).Left
        .Left = .Left + picStammdatenBack(0).Left
        .Left = .Left + lblStammdaten(AktIndex%).Left
        
        If (.Top + .Height > picBack(0).Height) Then
            .Top = picBack(0).Top
            .Top = .Top + picBack(0).Height - .Height - 300
            
            .Left = picBack(0).Left
            .Left = .Left + picStammdatenBack(0).Left
            .Left = .Left + txtStammdaten(AktIndex%).Left + txtStammdaten(AktIndex%).Width + 300
        End If
    
        .Enabled = Not (txtStammdaten(AktIndex).Locked) And (AktIndex% = 9)
        .TabIndex = txtStammdaten(AktIndex).TabIndex
        .tag = "0"
    Else
        AktIndex% = AktIndex% Mod 100
        .Left = picBack(0).Left '+ flxarbeit(0).Left + flxarbeit(0).ColPos(pos%) - .Width
        
        .Top = picBack(0).Top
        .Top = .Top + picStammdatenBack(2).Top
        .Top = .Top + txtStammdaten3(AktIndex%).Top + txtStammdaten3(AktIndex%).Height + 90
        
        .Left = picBack(0).Left
        .Left = .Left + picStammdatenBack(2).Left
        .Left = .Left + lblStammdaten3(AktIndex%).Left
        
        If (.Top + .Height > picBack(0).Height) Then
            .Top = picBack(0).Top
            .Top = .Top + picBack(0).Height - .Height - 300
            
            .Left = picBack(0).Left
            .Left = .Left + picStammdatenBack(2).Left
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

Sub AnzeigeAltePreise(AnzeigeText$, AktIndex%)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("AnzeigeAltePreise")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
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

h$ = AnzeigeText$
With flxAltePreise
    .Visible = False
    
    .Font.Name = wpara.FontName(0)
    .Font.Size = wpara.FontSize(0)
    
    .Rows = 1
    .FixedRows = 0
    .FixedCols = 0
    
    .ColAlignment(0) = flexAlignLeftCenter
    For i% = 1 To 2
        .ColAlignment(i%) = flexAlignRightCenter
    Next i%
    
    .ColWidth(0) = TextWidth(String(9, "9"))
    .ColWidth(1) = TextWidth(String(10, "X"))
    .ColWidth(2) = TextWidth(String(10, "X"))
    .Width = .ColWidth(0) + .ColWidth(1) + .ColWidth(2) + 90
    .Height = flxarbeit(0).Height
    
    .Rows = 0
    .AddItem "Datum" + vbTab + "EK" + vbTab + "VK"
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
        .Top = .Top + picStammdatenBack(1).Top
        .Top = .Top + txtStammdaten2(AktIndex%).Top + txtStammdaten2(AktIndex%).Height + 90
        
        .Left = picBack(0).Left
        .Left = .Left + picStammdatenBack(1).Left
        .Left = .Left + lblStammdaten2(AktIndex%).Left
        
        If (.Top + .Height > picBack(0).Height) Then
            .Top = picBack(0).Top
            .Top = .Top + picBack(0).Height - .Height - 300
            
            .Left = picBack(0).Left
            .Left = .Left + picStammdatenBack(1).Left
            .Left = .Left + txtStammdaten2(AktIndex%).Left + txtStammdaten2(AktIndex%).Width + 300
        End If
    
        .Enabled = Not (txtStammdaten2(AktIndex).Locked) And (AktIndex% = 9)
        .TabIndex = txtStammdaten2(AktIndex).TabIndex
        .tag = "0"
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

'Function InfoTexteAusdruck%()
''DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
'Call DefErrFnc("InfoTexteAusdruck%")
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
'Dim i%, j%, ErstZeile%, drucken%, ze%, KuNr%, y%
'Dim Alphabetisch%, ab%, bis%, lauf%, SerienBrief%
'Dim AltRecno&, kAltRecno&, uAltRecno&
'Dim h$, Key$
'
'Dim KuMax%, KundeNeu%, p%, gedruckt%, NextMulti%, InklKopf%, LastInkl%, DruckSortierung%
'Dim SollStartMonat%, SERIEN_BRIEF%
'Dim ok%, iGeb%, jahr%, NurInTaxe%
'Dim proz!
'Dim Rabatt#
'Dim KunNam$, KunAdr$, h2$, AuswahlKz$, TrennChar1$, TrennChar2$, pzn$
'
'Call StartAnimation(Me, "Ausdruck wird erstellt ...")
'
'Alphabetisch% = True
'
'BezugTitel$ = "Infotexte"
'
'AnzDruckSpalten% = 5
'ReDim DruckSpalte(AnzDruckSpalten% - 1)
'With DruckSpalte(0)
'    .Titel = "Pzn"
'    .TypStr = String$(8, "9")
'    .Ausrichtung = "L"
'End With
'With DruckSpalte(1)
'    .Titel = "Artikel"
'    .TypStr = String$(38, "X")
'    .Ausrichtung = "L"
'End With
'With DruckSpalte(2)
'    .Titel = ""
'    .TypStr = String$(7, "X")
'    .Ausrichtung = "R"
'End With
'With DruckSpalte(3)
'    .Titel = ""
'    .TypStr = String$(4, "X")
'    .Ausrichtung = "L"
'End With
'With DruckSpalte(4)
'    .Titel = "NurTaxe"
'    .TypStr = String$(5, "X")
'    .Ausrichtung = "Z"
'End With
'
'Call InitDruckZeile(True)
'
'DruckSeite% = 0
'
'
'With flxDruckSort
'    .Rows = 0
'    .Cols = 3
'End With
'
'For AktDruckModus% = 0 To 1
'    ErstZeile% = True
'    ze% = 0
'
'    If (AktDruckModus% = 0) Then
'    Else
'        ab% = 0
'        bis% = flxDruckSort.Rows - 1
'    End If
'
'    lauf% = ab% - 1
'    Do
'        If (AktDruckModus% = 0) Then
'            If (ErstZeile%) Then
'                SQLStr$ = "SELECT DISTINCT Pzn FROM ArtikelInfo"
'                On Error Resume Next
'                ArtikelInfoRec.Close
'                Err.Clear
'                On Error GoTo DefErr
'                ArtikelInfoRec.Open SQLStr, Artikel.ActiveConn
'            Else
'                ArtikelInfoRec.MoveNext
'            End If
'            ErstZeile = 0
'
'            If (ArtikelInfoRec.EOF) Then
'                Exit Do
'            End If
'
'            pzn = PznString(ArtikelInfoRec!pzn)
'        Else
'            With flxDruckSort
'                lauf% = lauf% + 1
'                If (lauf% >= .Rows) Then
'                    Exit Do
'                End If
'                pzn$ = .TextMatrix(lauf%, 0)
'            End With
'        End If
'
'        drucken% = True
'        If (drucken%) Then
'            If (ErstZeile%) And (AktDruckModus% = 1) Then
'                Call DruckKopf
'                ErstZeile% = 0
'            End If
'
'            NurInTaxe% = 0
'            FabsErrf = 99
'
'            SQLStr$ = "SELECT * FROM Artikel WHERE PZN = " + pzn
'            FabsErrf = Artikel.OpenRecordset(ArtikelRec, SQLStr)
'            If (FabsErrf <> 0) Then
'                SQLStr$ = "SELECT * FROM TAXE WHERE PZN = " + pzn
'                'Set TaxeRec = TaxeDB.OpenRecordset(SQLStr$)
'                On Error Resume Next
'                TaxeRec.Close
'                Err.Clear
'                On Error GoTo DefErr
'                TaxeRec.Open SQLStr, taxeAdoDB.ActiveConn
'                If (TaxeRec.EOF = False) Then
'                    FabsErrf = 0
'                    NurInTaxe% = True
'                    Call Taxe2ast(pzn$)
'                End If
'            End If
'            ArtikelRec.Close
'
'            If (AktDruckModus% = 0) Then
''                h2$ = ""
'                If (FabsErrf% = 0) Then
'                    h2$ = ast.kurz + ast.meng + ast.meh
'                    h$ = pzn$ + vbTab + h2$ + vbTab
'                    flxDruckSort.AddItem h$
'                End If
'            Else
'                h$ = ast.pzn
'                h$ = h$ + vbTab + ast.KurzNeu
'                h$ = h$ + vbTab + ast.MengNeu
'                h$ = h$ + vbTab + ast.meh
'                h$ = h$ + vbTab
'
'                If (NurInTaxe%) Then
'                    h$ = h$ + Chr$(214)
'                End If
'                h$ = h$ + vbTab
'
'                Call DruckZeile(h$)
'
'                Printer.FontSize = DruckFontSize% - 2
'                SQLStr$ = "SELECT * FROM ArtikelInfo WHERE PZN=" + ast.pzn + " ORDER BY LaufNr"
'                On Error Resume Next
'                ArtikelInfoRec.Close
'                Err.Clear
'                On Error GoTo DefErr
'                ArtikelInfoRec.Open SQLStr, Artikel.ActiveConn
'                Do
'                    If (ArtikelInfoRec.EOF) Then
'                        Exit Do
'                    End If
'
'                    h = CheckNullStr(ArtikelInfoRec!TextZeile)
'                    If (h <> "") Then
'                        h$ = vbTab + h$ + vbTab + vbTab + vbTab
'                        Call DruckZeile(h$)
'                    End If
'
'                    ArtikelInfoRec.MoveNext
'                Loop
'                ArtikelInfoRec.Close
'                Printer.FontSize = DruckFontSize%
'
'                Printer.CurrentY = Printer.CurrentY + 90
'
'                If (Printer.CurrentY > Printer.ScaleHeight - 1100) Then
'                    Call DruckFuss
'                    Call DruckKopf
'                End If
'            End If
'        End If
'    Loop
'
'    With flxDruckSort
'        If (.Rows = 0) Then
'            Exit For
'        End If
'
'        .row = 0
'        If (Alphabetisch%) Then
'            .col = 1
'        End If
'        .RowSel = .Rows - 1
'        .ColSel = .col
'        .Sort = 5
'    End With
'Next AktDruckModus%
'
'If (ErstZeile% = 0) Then
'    Call DruckFuss(False)
'    Printer.EndDoc
'End If
'
'InfoTexteAusdruck% = Not (ErstZeile%)
'
'Call StopAnimation(Me)
'
'Call DefErrPop
'End Function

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
Dim i%, j%, TxtHe%, LblHe%, iAdd%, X%, spBreite%, iRows%, RowsNeeded%, PixelX%
Dim OrgTab%, RowsForHeight%(2)
Dim wi&, MaxWi&
Dim h$
Dim c As Control

Ueberschriften = 0  ' True

PixelX = Screen.Width / Screen.TwipsPerPixelX

With tabStammdaten
    OrgTab% = .Tab
    
    For i% = 0 To (.Tabs - 1)
        .TabVisible(i%) = True
    Next i%
End With

Font.Name = wpara.FontName(0)
Font.Size = wpara.FontSize(0)

For i% = 0 To 0
    With picStammdatenBack(0)
        .Left = wpara.LinksX + 15
        .Top = tabStammdaten.Top + .TextHeight("Äg") * 2 - 60 '(300 * wpara.BildFaktor)
        .Width = tabStammdaten.Width - 30 '- 3 * wpara.LinksX
        .Height = tabStammdaten.Height - (.Top - tabStammdaten.Top) - 210
        .BorderStyle = 0
        
'        .Width = .Width * 10
'        .Height = .Height * 5
        
        .BackColor = RGB(232, 217, 172)
'        Call wpara.FillGradient(picStammdatenBack(0), 0, 0, .ScaleWidth / Screen.TwipsPerPixelX, .ScaleHeight / Screen.TwipsPerPixelY, RGB(232, 217, 172), RGB(252, 247, 202))
'        picStammdatenBack(0).Line (0, .ScaleHeight - (50 * wpara.BildFaktor) * 15)-(.ScaleWidth, .ScaleHeight), .BackColor, BF
    End With
Next i
For i% = 1 To 7
    With picStammdatenBack(i)
        .Left = picStammdatenBack(0).Left
        .Top = picStammdatenBack(0).Top
'        .Width = picStammdatenBack(0).Width
'        .Height = picStammdatenBack(0).Height
        .Width = 900
        .Height = 900
        .BorderStyle = picStammdatenBack(0).BorderStyle
        
        .BackColor = picStammdatenBack(0).BackColor
'        BitBlt .hdc, 0, 0, .ScaleWidth / Screen.TwipsPerPixelX, .ScaleHeight / Screen.TwipsPerPixelY, picStammdatenBack(0).hdc, 0, 0, SRCCOPY
    End With
Next i
With picStammdatenBackLeer
    .Left = picStammdatenBack(0).Left
    .Top = picStammdatenBack(0).Top
    .Width = picStammdatenBack(0).Width
    .Height = picStammdatenBack(0).Height
    .BorderStyle = picStammdatenBack(0).BorderStyle
    
'    .BackColor = RGB(150, 150, 150)
'''    Call wpara.FillGradient(picStammdatenBackLeer, 0, 0, .ScaleWidth / Screen.TwipsPerPixelX, .ScaleHeight / Screen.TwipsPerPixelY, RGB(150, 150, 150), RGB(232, 217, 172))
'    picStammdatenBackLeer.Line (0, .ScaleHeight - (50 * wpara.BildFaktor) * 15)-(.ScaleWidth, .ScaleHeight), .BackColor, BF
    .Visible = False
    .Enabled = False
End With

On Error Resume Next
For Each c In Controls
    If (TypeOf c Is Label) Then
        c.BackStyle = 0 'duchsichtig
'    ElseIf (TypeOf c Is CheckBox) Or (TypeOf c Is OptionButton) Then
'        c.Caption = ""
'        c.Height = 0
'        c.Width = 0
    End If
    
'    If (InStr(c.Name, "Stammdaten") > 0) Or (InStr(c.Name, "Section") > 0) Then
    If (c.Name = picStammdatenBack(0).Name) Then
'        c.BackColor = RGB(232, 217, 172)
'        If (c.Index = 0) Then
'            Call wpara.FillGradient(c, 0, 0, c.ScaleWidth / Screen.TwipsPerPixelX, c.ScaleHeight / Screen.TwipsPerPixelY, RGB(232, 217, 172), RGB(252, 247, 202))
'            c.Line (0, c.ScaleHeight - (50 * wpara.BildFaktor) * 15)-(c.ScaleWidth, c.ScaleHeight), c.BackColor, BF
'        Else
'            BitBlt c.hdc, 0, 0, c.ScaleWidth / Screen.TwipsPerPixelX, c.ScaleHeight / Screen.TwipsPerPixelY, picStammdatenBack(0).hdc, 0, 0, SRCCOPY
'        End If
    ElseIf (c.Container.Name = picStammdatenBack(0).Name) Then
'        c.Font.Name = Font.Name
'        c.Font.Size = wpara.FontSize(0) 'Font.Size 'i%
        If (Left(c.Name, 10) = "lblSection") Then
            c.Font.Size = wpara.FontSize(1) + 4
        End If
        
        If (TypeOf c Is TextBox) Or (TypeOf c Is ComboBox) Then
            c.BackColor = vbWhite
        Else
            c.BackColor = RGB(232, 217, 172)
        End If
        
'        If (TypeOf c Is TextBox) Or (TypeOf c Is Label) Or (TypeOf c Is CheckBox) Or (TypeOf c Is OptionButton) Or (TypeOf c Is ComboBox) Then
        If (TypeOf c Is TextBox) Or (TypeOf c Is Label) Or (TypeOf c Is ComboBox) Then
            If (PixelX <= 1024) Then
                c.Font.Size = lblStammdaten(0).Font.Size
            End If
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
'                .FillStyle = flexFillRepeat
'                .row = 0
'                .col = 0
'                .RowSel = .Rows - 1
'                .ColSel = .Cols - 1
'                .CellFontSize = i%
'                .FillStyle = flexFillSingle
                .row = .FixedRows
                .col = .FixedCols
                
                .BorderStyle = 0
                .GridLines = flexGridFlat
                .GridLinesFixed = .GridLines
                .GridColorFixed = .GridColor
                .BackColor = vbWhite
                .BackColorBkg = vbWhite
                .BackColorFixed = RGB(199, 176, 123)
                If (.SelectionMode = flexSelectionFree) Then
                    .BackColorSel = RGB(135, 61, 52)
                    .ForeColorSel = vbWhite '.ForeColor
                Else
                    .BackColorSel = RGB(232, 217, 172)
                    .ForeColorSel = .ForeColor
                End If
                .Appearance = 0
            End With
        End If
    End If
Next
On Error GoTo DefErr

On Error Resume Next
For i% = 1 To 7
    Load picTab(i%)
Next i%
On Error GoTo DefErr

With picTab(0)
    .Left = picStammdatenBack(0).Left
    .Top = tabStammdaten.Top + 15
    .Height = picStammdatenBack(0).Top - .Top + 15
End With
For i = 0 To 7
    TabNamen(i + 1) = Trim(Mid$(tabStammdaten.TabCaption(i), 5))
    TabEnabled(i + 1) = True
'    Call PaintTab(i)
Next i
Call TabDisable

txtStammdaten(2).Width = TextWidth(String(7, "X")) + 90
txtStammdaten2(0).Width = TextWidth(String(8, "9")) + 90
txtStammdaten7(0).Width = txtStammdaten2(0).Width
txtStammdaten7(12).Width = TextWidth(String(4, "X")) + 90

If (para.Land = "A") Then
    txtStammdaten(2).Width = TextWidth(String(9, "X")) + 90
End If

LblHe% = lblStammdaten(0).Height
TxtHe% = txtStammdaten(0).Height
yDiff% = (TxtHe% - lblStammdaten(0).Height) / Screen.TwipsPerPixelY
yDiff% = (yDiff% \ 2) * Screen.TwipsPerPixelY
'yDiff% = TxtHe% - lblStammdaten(0).Height
        
'xadd = 120
'yAdd = yDiff + 30 + 15

Font.Bold = False   ' True

tabStammdaten.Tab = 0

For i% = 0 To 1
    With lblSection(i%)
'        .ForeColor = vbGrayText
        .Visible = Ueberschriften%
    End With
Next i%

With lblSection(0)
    Font.Name = .Font.Name
    Font.Size = .Font.Size
    Font.Bold = .Font.Bold
    
    .Left = wpara.LinksX
    .Top = wpara.NlTabY
    .Caption = "Artikel-Info"
    .Width = TextWidth(.Caption) + 450
End With

MaxWi = 0
For i% = 0 To 10
    lblStammdaten(i%).Left = wpara.LinksX + 150
    wi = lblStammdaten(i%).Width
    If (wi > MaxWi) Then
        MaxWi = wi
    End If
Next i%
txtStammdaten(0).Left = lblStammdaten(0).Left + MaxWi + 105
txtStammdaten(0).Width = txtStammdaten(2).Width
For i% = 1 To 10
    txtStammdaten(i%).Left = txtStammdaten(i% - 1).Left
    txtStammdaten(i%).Width = txtStammdaten(0).Width
Next i%

If (Ueberschriften) Then
    lblStammdaten(0).Top = lblSection(0).Top + lblSection(0).Height + SpaceY ' SpaceY(10)
Else
    lblStammdaten(0).Top = lblSection(0).Top
End If
For i% = 1 To 10
    iAdd% = SpaceY
    If (i% = 1) Then
        iAdd% = -LblHe%
'    ElseIf (i% = 2) Or (i% = 8) Then
'        iAdd% = 150 * wpara.BildFaktor
    End If
    
'    lblStammdaten(i%).Top = lblStammdaten(i% - 1).Top + TxtHe% + iAdd%
    lblStammdaten(i%).Top = lblStammdaten(i% - 1).Top + LblHe + iAdd%
Next i%

lblStammdaten(1).Visible = False
txtStammdaten(0).Width = TextWidth("XX") + 90
With txtStammdaten(1)
    .Width = TextWidth("999") + 90
    .Left = txtStammdaten(2).Left + txtStammdaten(2).Width - .Width
End With


X% = txtStammdaten(2).Left + txtStammdaten(2).Width + 1200
With lblSection(1)
    .Left = X%
    .Top = wpara.NlTabY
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
    .Left = X% + 150
    .Top = lblStammdaten(0).Top
    
    MaxWi = picStammdatenBackLeer.Width - 300 - .Left
    .Width = TextWidth(String(60, "X"))
    If (.Width > MaxWi) Then
        .Width = MaxWi
    End If
    .Height = .RowHeight(0) * 8 '+ 90
    .ColWidth(0) = .Width '- 90
    .ColWidth(1) = 0
    .ScrollBars = flexScrollBarVertical
    .BackColor = lblStammdaten(0).BackColor
    .BackColorBkg = .BackColor
    .tag = "0"
End With

MaxWi = 0
For i% = 11 To 13
    lblStammdaten(i%).Left = X% + 150
    wi = lblStammdaten(i%).Width
    If (wi > MaxWi) Then
        MaxWi = wi
    End If
Next i%
txtStammdaten(11).Left = lblStammdaten(11).Left + MaxWi + 105
txtStammdaten(11).Width = txtStammdaten(0).Width
For i% = 12 To 13
    txtStammdaten(i%).Left = txtStammdaten(i% - 1).Left
    txtStammdaten(i%).Width = txtStammdaten(0).Width
Next i%


lblStammdaten(11).Top = flxStammdaten(0).Top + flxStammdaten(0).Height + SpaceY(10)
For i% = 12 To 13
    iAdd% = SpaceY
    lblStammdaten(i%).Top = lblStammdaten(i% - 1).Top + LblHe% + iAdd%
Next i%
wi = flxStammdaten(0).Left + flxStammdaten(0).Width - txtStammdaten(11).Left
For i% = 11 To 13
    txtStammdaten(i%).Width = wi
Next i%

If (para.Land = "A") Then
    With flxStammdaten(0)
        .Height = .RowHeight(0) * 11 '+ 90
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
        .Width = TextWidth(.Caption) '+ 90
    End With
    With txtStammdaten(13)
        .Left = txtStammdaten(10).Left
        .Width = txtStammdaten(10).Width
        .TabIndex = lblStammdaten(13).TabIndex + 1
    End With
Else
    iAdd% = SpaceY
    With lblStammdaten(14)
        .Left = lblStammdaten(10).Left
        .Top = lblStammdaten(10).Top + LblHe% + iAdd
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

'-------------------------

tabStammdaten.Tab = 1

For i% = 0 To 2
    With lblSection2(i%)
'        .ForeColor = vbGrayText
''        .Font.Underline = True
        .Visible = Ueberschriften%
    End With
Next i%

With lblSection2(0)
    .Left = wpara.LinksX
    .Top = wpara.NlTabY
    .Caption = "Artikel-Preise"
    .Width = TextWidth(.Caption) + 450
End With

MaxWi = 0
For i% = 3 To 12
    lblStammdaten2(i%).Left = wpara.LinksX + 150
    wi = lblStammdaten2(i%).Width
    If (wi > MaxWi) Then
        MaxWi = wi
    End If
Next i%
lblStammdaten2(0).Left = lblStammdaten2(3).Left + MaxWi + 105
lblStammdaten2(1).Left = lblStammdaten2(0).Left + TextWidth(String(9, "9")) + 105
lblStammdaten2(2).Left = lblStammdaten2(1).Left + TextWidth(String(9, "9")) + 105

For i% = 0 To 2
    txtStammdaten2(i%).Left = lblStammdaten2(i%).Left
    txtStammdaten2(i% + 3).Left = lblStammdaten2(i%).Left
Next i%
For i% = 6 To 12
    txtStammdaten2(i%).Left = txtStammdaten2(0).Left
Next i%

If (Ueberschriften) Then
    lblStammdaten2(0).Top = lblSection2(0).Top + lblSection2(0).Height + SpaceY
Else
    lblStammdaten2(0).Top = lblSection2(0).Top
End If
For i% = 1 To 12
    iAdd% = SpaceY
    If (i% < 3) Or (i% = 10) Then
        iAdd% = -LblHe%
    ElseIf (i% = 3) Then
        iAdd% = SpaceY(0)
    ElseIf (i% = 6) Then
        iAdd% = -LblHe% / 2
'    ElseIf (i% = 7) Or (i% = 12) Then
'        iAdd% = LblHe% / 3
''    Else
''        iAdd% = 30
    End If
    lblStammdaten2(i%).Top = lblStammdaten2(i% - 1).Top + LblHe% + iAdd%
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
With txtStammdaten2(7)
    .Locked = True
    .Enabled = True
End With

With chkStammdaten2(0)
    .Left = lblStammdaten2(3).Left
    .Top = lblStammdaten2(12).Top + LblHe + SpaceY(15)
'    .Left = lblStammdaten2(2).Left + lblStammdaten2(2).Width - .Width
'    .Top = lblStammdaten2(12).Top
    .Enabled = False
End With
With chkStammdaten2(1)
'    .Left = lblStammdaten2(3).Left
    .Left = chkStammdaten2(0).Left
    .Top = chkStammdaten2(0).Top + chkStammdaten2(0).Height + 60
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

X% = txtStammdaten2(2).Left + txtStammdaten2(2).Width + 1200
With lblSection2(1)
    .Left = X%
    .Top = wpara.NlTabY
    .Caption = "Apotheke"
    .Width = TextWidth(.Caption) + 450
End With

MaxWi = 0
For i% = 13 To 14
    lblStammdaten2(i%).Left = X% + 150
    wi = lblStammdaten2(i%).Width
    If (wi > MaxWi) Then
        MaxWi = wi
    End If
Next i%
For i% = 13 To 14
    txtStammdaten2(i%).Left = lblStammdaten2(13).Left + MaxWi + 105
Next i%

lblStammdaten2(13).Top = lblStammdaten2(0).Top
For i% = 14 To 14
    iAdd% = SpaceY
    lblStammdaten2(i%).Top = lblStammdaten2(i% - 1).Top + LblHe% + iAdd%
Next i%

For i% = 13 To 14
    txtStammdaten2(i%).Top = lblStammdaten2(i%).Top - yDiff%
    txtStammdaten2(i%).Width = txtStammdaten(0).Width
Next i%

With lblSection2(2)
    .Left = lblSection2(1).Left
    .Top = lblStammdaten2(14).Top + LblHe + SpaceY(25)
    .Caption = "Netto-Netto-AEP"
    .Width = TextWidth(.Caption) + 450
End With

'With flxStammdaten2(0)
'    .Rows = 6
'    .Cols = 8
'    .FixedRows = 1
'    .FixedCols = 0
'    .Left = X% + 150
'
'    If (Ueberschriften) Then
'        .Top = lblSection2(2).Top + lblSection2(2).Height + SpaceY
'    Else
'        .Top = lblSection2(2).Top
'    End If
'
'    .FormatString = "<BelegDat|<Beleg|<Lieferant|>LM|>RetM|>RM|<Herkunft|>NNAep"
'
'    .Height = .RowHeight(0) * .Rows '+ 90
'
'    Font.Bold = True
'    .ColWidth(0) = TextWidth(String(7, "9"))
'    .ColWidth(1) = TextWidth(String(9, "9"))
'    .ColWidth(2) = TextWidth(String(9, "X"))
'    .ColWidth(3) = TextWidth(String(3, "9"))
'    .ColWidth(4) = TextWidth(String(3, "9"))
'    .ColWidth(5) = TextWidth(String(3, "9"))
'    .ColWidth(6) = TextWidth(String(25, "X"))
'    .ColWidth(7) = TextWidth(String(6, "9"))
'    Font.Bold = False
'
'    spBreite% = 0
'    For i% = 0 To .Cols - 1
'        If (.ColWidth(i%) > 0) Then
'            .ColWidth(i%) = .ColWidth(i%) + TextWidth("X")
'        End If
'        spBreite% = spBreite% + .ColWidth(i%)
'    Next i%
'    .Width = spBreite% '+ 90
'    .ScrollBars = flexScrollBarNone
'    .FocusRect = flexFocusNone
'    .HighLight = flexHighlightWithFocus
'End With
With flxStammdaten2(0)
    .Rows = 11
    .Cols = 3
    .FixedRows = 1
    .FixedCols = 0
    
    .Left = X% + 150
    
    If (Ueberschriften) Then
        .Top = lblSection2(2).Top + lblSection2(2).Height + SpaceY
    Else
        .Top = lblSection2(2).Top
    End If
    
    .Height = .RowHeight(0) * .Rows + 90
    
    Font.Bold = True
    .FormatString = "<Datum|<Lieferant|>RM|>NR|>RetM|<Herkunft|>NNAep|<Beleg|"
    
    .ColWidth(0) = TextWidth(String(8, "9"))
    .ColWidth(1) = TextWidth(String(8, "X"))
    .ColWidth(2) = TextWidth(String(4, "9"))
    .ColWidth(3) = TextWidth(String(4, "9"))
    .ColWidth(4) = TextWidth(String(4, "9"))
    .ColWidth(5) = TextWidth(String(15, "X"))
    .ColWidth(6) = TextWidth(String(6, "9"))
    .ColWidth(7) = TextWidth(String(10, "X"))
    .ColWidth(8) = wpara.FrmScrollHeight
    Font.Bold = False
    
    spBreite% = 0
    For j% = 0 To .Cols - 1
        If (.ColWidth(j%) > 0) And (j% < (.Cols - 1)) Then
            .ColWidth(j%) = .ColWidth(j%) + TextWidth("X")
        End If
        spBreite% = spBreite% + .ColWidth(j%)
    Next j%
    .Width = spBreite% '+ 90
    
    .ScrollBars = flexScrollBarVertical ' flexScrollBarNone 'Vertical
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
'--------------------------

tabStammdaten.Tab = 2

For i% = 0 To 3
    With lblSection3(i%)
'        .ForeColor = vbGrayText
'        .Font.Underline = True
        .Visible = Ueberschriften%
    End With
Next i%

With lblSection3(0)
    .Left = wpara.LinksX
    .Top = wpara.NlTabY
    .Caption = "allg. Lagerdaten"
    .Width = TextWidth(.Caption) + 450
End With

MaxWi = 0
For i% = 0 To 6
    lblStammdaten3(i%).Left = wpara.LinksX + 150
    wi = lblStammdaten3(i%).Width
    If (wi > MaxWi) Then
        MaxWi = wi
    End If
Next i%
txtStammdaten3(0).Left = lblStammdaten3(0).Left + MaxWi + 300
txtStammdaten3(0).Width = TextWidth(String(14, "9"))
For i% = 1 To 6
    txtStammdaten3(i%).Left = txtStammdaten3(i% - 1).Left
    txtStammdaten3(i%).Width = txtStammdaten3(0).Width
Next i%

If (Ueberschriften) Then
    lblStammdaten3(0).Top = lblSection3(0).Top + lblSection3(0).Height + SpaceY
Else
    lblStammdaten3(0).Top = lblSection3(0).Top
End If

For i% = 1 To 5
    iAdd% = SpaceY
'    If (i% = 4) Then
'        iAdd% = 30
'    End If
    lblStammdaten3(i%).Top = lblStammdaten3(i% - 1).Top + LblHe% + iAdd%
Next i%


With lblSection3(1)
    .Left = lblSection3(0).Left
    .Top = lblStammdaten3(5).Top + lblStammdaten3(5).Height + SpaceY(25)
    .Caption = "zus. Artikelinfo"
    .Width = TextWidth(.Caption) + 450
End With

If (Ueberschriften) Then
    lblStammdaten3(6).Top = lblSection3(1).Top + lblSection(1).Height + SpaceY
Else
    lblStammdaten3(6).Top = lblSection3(1).Top
End If

For i% = 0 To 6
    txtStammdaten3(i%).Top = lblStammdaten3(i%).Top - yDiff%
Next i%

txtStammdaten3(6).Width = txtStammdaten3(6).Width / 2 - 45

With lblStammdaten3(14)
    iAdd% = SpaceY
    .Left = wpara.LinksX + 150
    .Top = lblStammdaten3(6).Top + LblHe% + iAdd%
End With
With txtStammdaten3(14)
    .Width = txtStammdaten3(0).Width
    .Left = txtStammdaten3(0).Left
    .Top = lblStammdaten3(14).Top - yDiff%
End With
With lblStammdaten3(15)
    iAdd% = SpaceY
    .Left = wpara.LinksX + 150
    .Top = lblStammdaten3(14).Top + LblHe% + iAdd%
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




X% = txtStammdaten3(0).Left + txtStammdaten3(0).Width + 1200
With lblSection3(2)
    .Left = X%
    .Top = lblSection3(0).Top
    .Caption = "Bestelldaten"
    .Width = TextWidth(.Caption) + 450
End With


'''''''''''''''''''''''''''
MaxWi = 0
For i% = 9 To 13
    lblStammdaten3(i%).Left = X% + 150
    wi = lblStammdaten3(i%).Width
    If (wi > MaxWi) Then
        MaxWi = wi
    End If
Next i%
lblStammdaten3(7).Left = lblStammdaten3(9).Left + MaxWi + 105
lblStammdaten3(8).Left = lblStammdaten3(7).Left + TextWidth(String(9, "9")) + 105

For i% = 7 To 8
    txtStammdaten3(i%).Left = lblStammdaten3(i%).Left
    txtStammdaten3(i% + 2).Left = lblStammdaten3(i%).Left
Next i%
For i% = 11 To 13
    txtStammdaten3(i%).Left = txtStammdaten3(7).Left
Next i%

If (Ueberschriften) Then
    lblStammdaten3(7).Top = lblSection3(2).Top + lblSection3(2).Height + SpaceY
Else
    lblStammdaten3(7).Top = lblSection3(2).Top
End If
For i% = 8 To 12
    iAdd% = SpaceY
    If (i% = 8) Then
        iAdd% = -LblHe%
    ElseIf (i% = 9) Then
        iAdd% = SpaceY(0)
'    Else
'        iAdd% = -LblHe% / 2
    End If
    lblStammdaten3(i%).Top = lblStammdaten3(i% - 1).Top + LblHe% + iAdd%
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
    .Top = lblStammdaten3(12).Top + lblStammdaten3(12).Height + SpaceY(25)
    .Caption = "Lagerstände"
    .Width = TextWidth(.Caption) + 450
End With

If (Ueberschriften) Then
    lblStammdaten3(13).Top = lblSection3(3).Top + lblSection3(3).Height + SpaceY
Else
    lblStammdaten3(13).Top = lblSection3(3).Top
End If
With txtStammdaten3(13)
    .Top = lblStammdaten3(13).Top - yDiff%
    .Width = txtStammdaten3(7).Width
End With

With lblStammdaten3(16)
    .Left = lblStammdaten3(13).Left
    .Top = lblStammdaten3(13).Top + LblHe% + SpaceY
End With
With txtStammdaten3(17)
    .Left = txtStammdaten3(13).Left
    .Top = lblStammdaten3(16).Top - yDiff%
    .Width = txtStammdaten3(13).Width
End With

With flxStammdaten3(1)
    .Rows = 4
    .Cols = 6
    .FixedRows = 1
    .FixedCols = 1
    .Left = X% + 150
    
    .Top = lblStammdaten3(13).Top + LblHe% + SpaceY
        
    .FormatString = "<VkPlatz|>Ges.|>A|>B|>C|>D"
        
    .Height = .RowHeight(0) * .Rows '+ 90
    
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
    .Width = spBreite% '+ 90
    .ScrollBars = flexScrollBarNone
    .FocusRect = flexFocusNone
    .HighLight = flexHighlightWithFocus
    
    .Visible = False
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

'--------------------------

tabStammdaten.Tab = 3

'For i% = 1 To 2
'    Load lblSection4(i%)
'Next i%
For i% = 0 To 2
    With lblSection4(i%)
'        .ForeColor = vbGrayText
'        .Font.Underline = True
        .Visible = Ueberschriften%
    End With
Next i%

With flxStammdaten4(0)
    If (.Rows <= 1) Then
        .Rows = 14  '11
    End If
    RowsForHeight(0) = 14
    .Left = wpara.LinksX + 150
End With
With flxStammdaten4(1)
    If (.Rows <= 1) Then
        .Rows = 14
    End If
    RowsForHeight(1) = 14
End With
With flxStammdaten4(2)
    If (.Rows <= 1) Then
        .Rows = 6
    End If
    RowsForHeight(2) = 6
End With


For i% = 0 To 2
    With lblSection4(i%)
        .Top = wpara.NlTabY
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
        
        If (Ueberschriften) Then
            .Top = lblSection4(0).Top + lblSection4(0).Height + SpaceY
        Else
            .Top = lblSection4(0).Top
        End If
        .Left = lblSection4(i%).Left + 150
        
        iRows% = .Rows
'        If (iRows% > 11) Then
'            iRows% = 11
'        End If
        iRows = RowsForHeight(i)
        .Height = .RowHeight(0) * iRows% '+ 90
        
        Font.Bold = True
        If (i% = 0) Then
            .FormatString = "<Datum|>Menge|"
            
            .ColWidth(0) = TextWidth(String(8, "X"))
            .ColWidth(1) = TextWidth(String(8, "X"))
            .ColWidth(2) = wpara.FrmScrollHeight
        ElseIf (i% = 1) Then
            .FixedCols = 1
            
            h = "^"
            For j = 0 To 2
                h = h + "|>" + CStr(Year(Now) - j)
            Next j
            .FormatString = h
            
            For j = 0 To 3
                .ColWidth(j) = TextWidth(String(8, "X"))
            Next j
        Else
            .FormatString = "<Datum|<Lieferant|>RM|>NR|>RetM|<Herkunft|>NNAep|<Beleg|"
            
            .ColWidth(0) = TextWidth(String(8, "9"))
            .ColWidth(1) = TextWidth(String(8, "X"))
            .ColWidth(2) = TextWidth(String(4, "9"))
            .ColWidth(3) = TextWidth(String(4, "9"))
            .ColWidth(4) = TextWidth(String(4, "9"))
            .ColWidth(5) = TextWidth(String(15, "X"))
            .ColWidth(6) = TextWidth(String(6, "9"))
            .ColWidth(7) = TextWidth(String(10, "X"))
            .ColWidth(8) = wpara.FrmScrollHeight
        End If
        Font.Bold = False
        
        spBreite% = 0
        For j% = 0 To .Cols - 1
            If (.ColWidth(j%) > 0) And (j% < (.Cols - 1)) Then
                .ColWidth(j%) = .ColWidth(j%) + TextWidth("X")
            End If
            spBreite% = spBreite% + .ColWidth(j%)
        Next j%
        .Width = spBreite% '+ 90
        
        If (i = 0) Then
            .ScrollBars = flexScrollBarVertical
        Else
            .ScrollBars = flexScrollBarNone
        End If
        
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
'        .ForeColor = vbGrayText
'        .Font.Underline = True
        .Visible = Ueberschriften%
    End With
Next i%

With lblSection5(0)
    .Left = wpara.LinksX
    .Top = wpara.NlTabY
    .Caption = "PhCare"
    .Width = TextWidth(.Caption) + 450
End With

MaxWi = 0
For i% = 0 To 1
    lblStammdaten5(i%).Left = wpara.LinksX + 150
    wi = lblStammdaten5(i%).Width
    If (wi > MaxWi) Then
        MaxWi = wi
    End If
Next i%
txtStammdaten5(0).Left = lblStammdaten5(0).Left + MaxWi + 300
For i% = 1 To 1
    txtStammdaten5(i%).Left = txtStammdaten5(i% - 1).Left
    txtStammdaten5(i%).Width = txtStammdaten5(0).Width
Next i%

If (Ueberschriften) Then
    lblStammdaten5(0).Top = lblSection5(0).Top + lblSection5(0).Height + SpaceY
Else
    lblStammdaten5(0).Top = lblSection5(0).Top
End If
For i% = 1 To 1
    iAdd% = SpaceY
    lblStammdaten5(i%).Top = lblStammdaten5(i% - 1).Top + LblHe% + iAdd%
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
        
    .Height = .RowHeight(0) * .Rows '+ 90
    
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
    .Width = spBreite% '+ 90
    .ScrollBars = flexScrollBarNone
    .FocusRect = flexFocusNone
    .HighLight = flexHighlightWithFocus
End With
txtStammdaten5(1).Visible = False

'--------------------------

tabStammdaten.Tab = 5

For i% = 0 To 1
    With lblSection6(i%)
'        .ForeColor = vbGrayText
'        .Font.Underline = True
        .Visible = Ueberschriften%
    End With
Next i%

With lblSection6(0)
    .Left = wpara.LinksX
    .Top = wpara.NlTabY
    .Caption = "Lagereinteilung Vk-Lager"
    .Width = TextWidth(.Caption) + 450
End With

With flxStammdaten6(0)
    .Rows = 4
    .Cols = 6
    .FixedRows = 1
    .FixedCols = 1
    .Left = wpara.LinksX + 150
    
    If (Ueberschriften) Then
        .Top = lblSection6(0).Top + lblSection6(0).Height + SpaceY
    Else
        .Top = lblSection6(0).Top
    End If
    
    .FormatString = "^Lagerstand|^VK-Gesamt|^A|^B|^C|^D"
        
    .Height = .RowHeight(0) * .Rows '+ 90
    
    Font.Bold = True
    .ColWidth(0) = TextWidth(String(10, "X"))
    .ColWidth(1) = TextWidth(String(10, "9"))
    For i% = 2 To (.Cols - 1)
        .ColWidth(i%) = TextWidth(String(6, "9"))
    Next i%
    Font.Bold = False
    
    spBreite% = 0
    For i% = 0 To .Cols - 1
        If (.ColWidth(i%) > 0) Then
            .ColWidth(i%) = .ColWidth(i%) + TextWidth("X")
        End If
        spBreite% = spBreite% + .ColWidth(i%)
    Next i%
    .Width = spBreite% '+ 90
    .ScrollBars = flexScrollBarNone
    .FocusRect = flexFocusNone
    .HighLight = flexHighlightWithFocus
    .BackColor = lblStammdaten(0).BackColor
End With
With cmdF8
    .Width = TextWidth(.Caption) + 150
    .Height = wpara.ButtonY
    .Top = flxStammdaten6(0).Top
    .Left = flxStammdaten6(0).Left + flxStammdaten6(0).Width + 300
    .Visible = True
End With

With lblSection6(1)
    .Left = lblSection6(0).Left
    .Top = flxStammdaten6(0).Top + flxStammdaten6(0).Height + SpaceY(25)
    .Caption = "Sonstige Lager"
    .Width = TextWidth(.Caption) + 450
End With

With flxStammdaten6(1)
    .Rows = 4
    .Cols = 2
    .FixedRows = 1
    .FixedCols = 1
    .Left = wpara.LinksX + 150
    
    If (Ueberschriften) Then
        .Top = lblSection6(1).Top + lblSection6(1).Height + SpaceY
    Else
        .Top = lblSection6(1).Top
    End If
    
    .Height = .RowHeight(0) * .Rows '+ 90
    
    Font.Bold = True
    .ColWidth(0) = TextWidth(String(10, "X"))
    For i% = 1 To (.Cols - 1)
        .ColWidth(i%) = TextWidth(String(10, "9"))
    Next i%
    Font.Bold = False
    
    spBreite% = 0
    For i% = 0 To .Cols - 1
        If (.ColWidth(i%) > 0) Then
            .ColWidth(i%) = .ColWidth(i%) + TextWidth("X")
        End If
        spBreite% = spBreite% + .ColWidth(i%)
    Next i%
    .Width = spBreite% '+ 90
    .ScrollBars = flexScrollBarNone
    .FocusRect = flexFocusNone
    .HighLight = flexHighlightWithFocus
    
    .FillStyle = flexFillRepeat
    .row = 0
    .col = 1
    .RowSel = .row
    .ColSel = .Cols - 1
    .CellAlignment = flexAlignRightCenter
    .FillStyle = flexFillSingle
End With

'-------------------------

tabStammdaten.Tab = 6

For i% = 0 To 2
    With lblSection7(i%)
'        .ForeColor = vbGrayText
'        .Font.Underline = True
        .Visible = Ueberschriften%
    End With
Next i%

With lblSection7(0)
    .Left = wpara.LinksX
    .Top = wpara.NlTabY
    .Caption = "Artikel-Preise"
    .Width = TextWidth(.Caption) + 450
End With

MaxWi = 0
For i% = 3 To 11
    lblStammdaten7(i%).Left = wpara.LinksX + 150
    wi = lblStammdaten7(i%).Width
    If (wi > MaxWi) Then
        MaxWi = wi
    End If
Next i%
lblStammdaten7(0).Left = lblStammdaten7(3).Left + MaxWi + 105
lblStammdaten7(1).Left = lblStammdaten7(0).Left + TextWidth(String(9, "9")) + 105
lblStammdaten7(2).Left = lblStammdaten7(1).Left + TextWidth(String(9, "9")) + 105

If (Ueberschriften) Then
    lblStammdaten7(0).Top = lblSection7(0).Top + lblSection7(0).Height + SpaceY
Else
    lblStammdaten7(0).Top = lblSection7(0).Top
End If
For i% = 1 To 6
    iAdd = SpaceY
    If (i% < 3) Then
        iAdd% = -LblHe%
    ElseIf (i% = 3) Then
        iAdd% = SpaceY(0)
    ElseIf (i% = 4) Or (i% = 6) Then
        iAdd% = LblHe% / 2
    End If
    lblStammdaten7(i%).Top = lblStammdaten7(i% - 1).Top + LblHe% + iAdd%
Next i%



With lblSection7(1)
    .Left = lblSection7(0).Left
    .Top = lblStammdaten7(6).Top + LblHe + SpaceY(25)
    .Caption = "Artikel-Info"
    .Width = TextWidth(.Caption) + 450
End With

If (Ueberschriften) Then
    lblStammdaten7(7).Top = lblSection7(1).Top + lblSection7(1).Height + SpaceY
Else
    lblStammdaten7(7).Top = lblSection7(1).Top
End If

For i% = 8 To 11
    iAdd = SpaceY
    If (i% = 8) Then
        iAdd% = -LblHe%
    End If
    lblStammdaten7(i%).Top = lblStammdaten7(i% - 1).Top + LblHe% + iAdd%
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

With chkStammdaten7(0)
    .Left = lblStammdaten7(3).Left
    .Top = lblStammdaten7(11).Top + LblHe + SpaceY(25)
'    .Left = lblStammdaten2(2).Left + lblStammdaten2(2).Width - .Width
'    .Top = lblStammdaten2(12).Top
    .Enabled = True
End With

X% = txtStammdaten7(2).Left + txtStammdaten7(2).Width + 1200
With lblSection7(2)
    .Left = X%
    .Top = wpara.NlTabY
    .Caption = "zus. Info"
    .Width = TextWidth(.Caption) + 450
End With

MaxWi = 0
For i% = 12 To 23
    lblStammdaten7(i%).Left = X% + 150
    wi = lblStammdaten7(i%).Width
    If (wi > MaxWi) Then
        MaxWi = wi
    End If
Next i%
For i% = 12 To 23
    txtStammdaten7(i%).Left = lblStammdaten7(12).Left + MaxWi '+ 105
Next i%

lblStammdaten7(12).Top = lblStammdaten7(0).Top
For i% = 13 To 23
    iAdd% = SpaceY
    lblStammdaten7(i%).Top = lblStammdaten7(i% - 1).Top + LblHe% + iAdd%
Next i%

For i% = 12 To 23
    txtStammdaten7(i%).Top = lblStammdaten7(i%).Top - yDiff%
    txtStammdaten7(i%).Width = txtStammdaten7(12).Width
Next i%


X% = txtStammdaten7(12).Left + txtStammdaten7(12).Width + 600

MaxWi = 0
For i% = 24 To 25
    lblStammdaten7(i%).Left = X% '+ 150
    wi = lblStammdaten7(i%).Width
    If (wi > MaxWi) Then
        MaxWi = wi
    End If
Next i%
For i% = 24 To 25
    txtStammdaten7(i%).Left = lblStammdaten7(24).Left + MaxWi '+ 105
Next i%

lblStammdaten7(24).Top = lblStammdaten7(12).Top
For i% = 25 To 25
    iAdd% = SpaceY
    lblStammdaten7(i%).Top = lblStammdaten7(i% - 1).Top + TxtHe% + iAdd%
Next i%

For i% = 24 To 25
    txtStammdaten7(i%).Top = lblStammdaten7(i%).Top - yDiff%
    txtStammdaten7(i%).Width = txtStammdaten7(12).Width
Next i%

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

tabStammdaten.Tab = 7

For i% = 0 To 0
    With lblSection8(i%)
'        .ForeColor = vbGrayText
'        .Font.Underline = True
        .Visible = Ueberschriften%
    End With
Next i%

With lblSection8(0)
    .Left = wpara.LinksX
    .Top = wpara.NlTabY
    .Caption = "Gespeicherte Verfalldaten"
    .Width = TextWidth(.Caption) + 450
End With

With flxStammdaten8(0)
    .Cols = 4
    .Rows = 2
    .FixedRows = 1
    .FixedCols = 3
    
    .FormatString = ">Id|^Verfall-Datum (MMJJ)|>Bestand ALT|>Bestand NEU"
    .Rows = 1
    .SelectionMode = flexSelectionFree
    .BackColor = vbWhite
    .FocusRect = flexFocusNone
    
    .ColWidth(0) = 0    'TextWidth("999999")
    For i = 1 To 3
        .ColWidth(i) = TextWidth(String(19, "9"))
    Next i

'    Call VerfallBefuellen

    If (Ueberschriften) Then
        .Top = lblSection8(0).Top + lblSection8(0).Height + SpaceY
    Else
        .Top = lblSection8(0).Top
    End If

    .Left = wpara.LinksX + 150
    .Height = .RowHeight(0) * 11 '+ 90
    
    spBreite% = 0
    For i% = 0 To .Cols - 1
        spBreite% = spBreite% + .ColWidth(i%)
    Next i%
    .Width = spBreite% '+ 90
    
'    .row = 1
'    .col = .Cols - 1
'    .ColSel = .Cols - 1
End With
    
'-------------------------
''''''''''''''''
'With Me
'    .ForeColor = RGB(180, 180, 180) ' vbWhite
'
'    .FillStyle = vbSolid
'    .FillColor = RGB(232, 217, 172)
'    .FillColor = RGB(200, 200, 200)
'    RoundRect .hdc, picTab(0).Left / Screen.TwipsPerPixelX - 1, picTab(0).Top / Screen.TwipsPerPixelY - 1, (picStammdatenBack(0).Left + picStammdatenBack(0).Width) / Screen.TwipsPerPixelX + 1, (picStammdatenBack(0).Top + picStammdatenBack(0).Height) / Screen.TwipsPerPixelY + 1 + 10, 20, 20
'
'    .FillColor = RGB(200, 200, 200)
''    RoundRect .hdc, picTab(0).Left / Screen.TwipsPerPixelX - 1, picTab(0).Top / Screen.TwipsPerPixelY - 1, (picStammdatenBack(0).Left + picStammdatenBack(0).Width) / Screen.TwipsPerPixelX + 1, picTab(0).Top / Screen.TwipsPerPixelY + 20, 10, 10
''    Me.Line (picTab(0).Left + 15, picTab(0).Top + 150)-(picStammdatenBack(0).Left + picStammdatenBack(0).Width - 30, picTab(0).Top + 600), .FillColor, BF
'
'    .FillColor = RGB(232, 217, 172)
'    .ForeColor = .FillColor
'    RoundRect .hdc, picTab(0).Left / Screen.TwipsPerPixelX, (picStammdatenBack(0).Top + picStammdatenBack(0).Height) / Screen.TwipsPerPixelY + 1 - 11, (picStammdatenBack(0).Left + picStammdatenBack(0).Width) / Screen.TwipsPerPixelX, (picStammdatenBack(0).Top + picStammdatenBack(0).Height) / Screen.TwipsPerPixelY + 1 + 9, 20, 20
'End With
    
With nlcmdF8
    .Init
    .AutoSize = True
    .Left = cmdF8.Left
    .Top = cmdF8.Top
    .Caption = cmdF8.Caption
    .TabIndex = cmdF8.TabIndex
    .Enabled = cmdF8.Enabled
    .Default = cmdF8.Default
    .Cancel = cmdF8.Cancel
    .Visible = True
End With
cmdF8.Visible = False
    
With picBack(0)
    .ForeColor = RGB(180, 180, 180) ' vbWhite
    .FillStyle = vbSolid
    .FillColor = RGB(232, 217, 172)
    RoundRect .hdc, tabStammdaten.Left / Screen.TwipsPerPixelX, tabStammdaten.Top / Screen.TwipsPerPixelY, (tabStammdaten.Left + tabStammdaten.Width) / Screen.TwipsPerPixelX, (tabStammdaten.Top + tabStammdaten.Height) / Screen.TwipsPerPixelY, 20, 20
    
    .FillColor = RGB(200, 200, 200)
    RoundRect .hdc, tabStammdaten.Left / Screen.TwipsPerPixelX, tabStammdaten.Top / Screen.TwipsPerPixelY, (tabStammdaten.Left + tabStammdaten.Width) / Screen.TwipsPerPixelX, tabStammdaten.Top / Screen.TwipsPerPixelY + 20, 10, 10
    picBack(0).Line (tabStammdaten.Left + 15, tabStammdaten.Top + 150)-(tabStammdaten.Left + tabStammdaten.Width - 30, tabStammdaten.Top + 600), .FillColor, BF
End With


On Error Resume Next
For Each c In Controls
    If (c.tag <> "0") Then
        If (c.Container.Name = picStammdatenBack(0).Name) Then
            If (TypeOf c Is Label) Then
                c.BackStyle = 0 'duchsichtig
            ElseIf (TypeOf c Is TextBox) Or (TypeOf c Is ComboBox) Then
                If (TypeOf c Is ComboBox) Then
                    Call wpara.ControlBorderless(c)
                ElseIf (c.Appearance = 1) Then
                    Call wpara.ControlBorderless(c, 2, 2)
                Else
                    Call wpara.ControlBorderless(c, 1, 1)
                End If
                
'                c.BackColor = vbWhite
'                With c.Container
'                    .ForeColor = RGB(180, 180, 180) ' vbWhite
'                    .FillStyle = vbSolid
'                    .FillColor = vbWhite
'
'                    RoundRect .hdc, (c.Left - 60) / Screen.TwipsPerPixelX, (c.Top - 30) / Screen.TwipsPerPixelY, (c.Left + c.Width + 60) / Screen.TwipsPerPixelX, (c.Top + c.Height + 15) / Screen.TwipsPerPixelY, 10, 10
'                End With
            ElseIf (TypeOf c Is CheckBox) Or (TypeOf c Is OptionButton) Then
                With c
                    .BackColor = GetPixel(.Container.hdc, .Left / Screen.TwipsPerPixelX - 2, .Top / Screen.TwipsPerPixelY)
                    .Height = 0
                    .Width = .Height * 3 / 4 '- 30
                End With
                If (c.Name = "chkStammdaten2") Then
                    If (c.index > 0) Then
                        Load lblchkStammdaten2(c.index)
                    End If
                    With lblchkStammdaten2(c.index)
                        .Caption = c.Caption
                        .Left = c.Left + c.Width + 60
                        .Top = c.Top
                        .Width = TextWidth(.Caption) + 90
                        .TabIndex = c.TabIndex
                        .Visible = True
                    End With
                ElseIf (c.Name = "chkStammdaten7") Then
                    If (c.index > 0) Then
                        Load lblchkStammdaten7(c.index)
                    End If
                    With lblchkStammdaten7(c.index)
                        .Caption = c.Caption
                        .Left = c.Left + c.Width + 60
                        .Top = c.Top
                        .Width = TextWidth(.Caption) + 90
                        .TabIndex = c.TabIndex
                        .Visible = True
                    End With
                End If
            End If
        End If
    End If
Next
On Error GoTo DefErr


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

'Function Artikelgruppe$(ag%)
''DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
'Call DefErrFnc("Artikelgruppe$")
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
'Dim i%, ARTGRUPPEN_ID%, X%
'Dim h$, z$, AgNeu$, ret$
'
'ret$ = ""
'
'h$ = "ARTGRP.DAT"
'If (Dir$(h$) <> "") Then
'    ARTGRUPPEN_ID% = FreeFile
'    Open h$ For Input As #ARTGRUPPEN_ID%
'    Do
'        If (EOF(ARTGRUPPEN_ID%)) Then
'            Exit Do
'        End If
'        Line Input #ARTGRUPPEN_ID%, z$
'        If (ag% < 0) Then
'            ret$ = ret$ + Left$(z$, 2) + "@" + Mid$(z$, 4) + "@" + vbCr
'        ElseIf (Val(Left$(z$, 2)) = ag%) Then
'            ret$ = Mid$(z$, 4)
'            Exit Do
'        End If
'    Loop
'    Close #ARTGRUPPEN_ID%
'End If
'
'Artikelgruppe$ = ret$
'
'Call DefErrPop
'End Function
'
'Function GetMindestAnsatz!(MinCode$)
''DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
'Call DefErrFnc("GetMindestAnsatz!")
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
'Dim ret!
'
'If MinCode$ = "1" Then
'    '1 Code nur für Wasser
'    ret! = 5
'Else
'    'alle anderen
'    ret! = 30
'End If
'
'GetMindestAnsatz! = ret!
'
'Call DefErrPop
'End Function

'Function ArtikelAufLagernehmen%()
''DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
'Call DefErrFnc("ArtikelAufLagernehmen%")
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
'Dim ret%
'Dim OrgAsatz&, OrgSsatz&
'
'ret% = 0
'
'If (StammdatenModus% > 0) And (Hsatz& = 0) Then
'    Hsatz& = 1
'    ret% = True
'ElseIf (Asatz& > 0) And (Ssatz& > 0) Then
'Else
'    Asatz& = 1
'    Ssatz = 1
'    ret% = True
'
''    OrgAsatz& = Asatz&
''    OrgSsatz& = Ssatz&
''
''    ArtikelAusMerkzettel% = 1
''    frmInStamm.Show 1
''
''    If (OrgAsatz& <> Asatz&) Or (OrgSsatz& <> Ssatz&) Then
''        ret% = True
''    End If
'End If
'
'ArtikelAufLagernehmen% = ret%
'
'Call DefErrPop
'End Function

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

'Sub MachEtiketten()
''DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
'Call DefErrFnc("MachEtiketten")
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
'Dim pp%, ppMax%, ppGes%
'Dim etik As clsEtiketten
'
'pp% = 0
'If (Asatz& > 0) And (Ssatz& > 0) Then
'    If (StammdatenPzn$ <> "9999999") And (ass.poslag > 0) Then
'        pp% = PosArtikel%
'    End If
'End If
'If (pp%) Then
'    pp% = Abs(MessageBox("Etiketten für diesen Artikel erzeugen?", vbQuestion Or vbYesNo Or vbDefaultButton1) = vbYes)
'End If
'
'If (pp% = 0) Then
'    Call DefErrPop: Exit Sub
'End If
'
'Set etik = New clsEtiketten
'
'etik.OpenDatei
'If (etik.DateiLen = 0) Then
'    etik.ErstMax = 0
'    etik.erstges = 0
'    etik.erstrest = String(etik.DateiLen, 0)
'    etik.PutRecord (1)
'End If
'
'Call etik.SatzLock(1)
'Call etik.GetRecord(1)
'ppMax% = etik.ErstMax
'ppGes% = etik.erstges
'
'etik.pzn = StammdatenPzn$
'etik.menge = ass.poslag
'etik.druck = " "
'etik.zusatz = "  "
'etik.Asatz = 0
'etik.Lief = 0
'etik.datum = 0
'etik.Knr = 0    'String(2, 0)
'etik.rest = String(44, 0)
'ppMax% = ppMax% + 1
'etik.PutRecord (ppMax% + 1)
'ppGes% = ppGes% + ass.poslag
'
'Call etik.GetRecord(1)
'etik.ErstMax = ppMax%
'etik.erstges = ppGes%
'Call etik.PutRecord(1)
'Call etik.SatzUnLock(1)
'
'etik.CloseDatei
'
'Call DefErrPop
'End Sub

'Sub MachEtiketten()
''DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
'Call DefErrFnc("MachEtiketten")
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
'Dim pp%, ppMax%, ppGes%
'Dim lRecs&
'Dim s$
'Dim etik As clsEtiketten
'Dim etikettenDB As clsEtikettenDB
'
'pp% = 0
'If (Asatz& > 0) And (Ssatz& > 0) Then
'    If (StammdatenPzn$ <> "9999999") And (ass.poslag > 0) Then
'        pp% = PosArtikel%
'    End If
'End If
'If (pp%) Then
'    pp% = Abs(MessageBox("Etiketten für diesen Artikel erzeugen?", vbQuestion Or vbYesNo Or vbDefaultButton1) = vbYes)
'End If
'
'If (pp% = 0) Then
'    Call DefErrPop: Exit Sub
'End If
'
'Set etik = New clsEtiketten
'Set etikettenDB = New clsEtikettenDB
'
'If (etikettenDB.DBvorhanden) Then
'    Call etikettenDB.OpenDB
'
'    etik.pzn = StammdatenPzn$
'    etik.menge = ass.poslag
'    etik.druck = " "
'    etik.zusatz = "  "
'    etik.Asatz = 0
'    etik.Lief = 0
'    etik.datum = 0
'    etik.Knr = 0    'String(2, 0)
'    etik.rest = String(44, 0)
'    ppMax% = ppMax% + 1
'
'    With etik
'        If (.datum > 0) Then
'            s = sDate(.datum)
'        Else
'            s = "010100"
'        End If
'        s = Left(s, 2) + "." + Mid(s, 3, 2) + ".20" + Mid(s, 5, 2) '+ " " + Format(zeit! \ 3600!, "00") + ":" + Format((zeit! Mod 3600!) \ 60, "00")
'
'        SQLStr = "INSERT INTO Etiketten (Pzn,Typ,Datum,Menge,Knr,Lief,Druck)"
'        SQLStr = SQLStr + " VALUES (" + .pzn + "," + CStr(.Typ) + ",'" + s + "'," + CStr(.menge) + "," + CStr(.Knr) + "," + CStr(.Lief)
'        SQLStr = SQLStr + ",'" + .druck + "'"
'        SQLStr = SQLStr + ")"
'        Call etikettenDB.ActiveConn.Execute(SQLStr, lRecs&, adExecuteNoRecords)
'    End With
'
'    etikettenDB.CloseDB
'Else
'    etik.OpenDatei
'    If (etik.DateiLen = 0) Then
'        etik.ErstMax = 0
'        etik.erstges = 0
'        etik.erstrest = String(etik.DateiLen, 0)
'        etik.PutRecord (1)
'    End If
'
'    Call etik.SatzLock(1)
'    Call etik.GetRecord(1)
'    ppMax% = etik.ErstMax
'    ppGes% = etik.erstges
'
'    etik.pzn = StammdatenPzn$
'    etik.menge = ass.poslag
'    etik.druck = " "
'    etik.zusatz = "  "
'    etik.Asatz = 0
'    etik.Lief = 0
'    etik.datum = 0
'    etik.Knr = 0    'String(2, 0)
'    etik.rest = String(44, 0)
'    ppMax% = ppMax% + 1
'    etik.PutRecord (ppMax% + 1)
'    ppGes% = ppGes% + ass.poslag
'
'    Call etik.GetRecord(1)
'    etik.ErstMax = ppMax%
'    etik.erstges = ppGes%
'    Call etik.PutRecord(1)
'    Call etik.SatzUnLock(1)
'
'    etik.CloseDatei
'End If
'
'Call DefErrPop
'End Sub

'Sub PermanentInventur()
''DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
'Call DefErrFnc("PermanentInventur")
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
'Dim i%, AnzDS%, ErstZeile%, iKeyLen%, abl%
'Dim AltRecno&, OrgRecno&, l&
'Dim AltKey$, h$, h2$, pzn$, SollLac$, IniKey$(1)
'
'Do
'    h$ = Trim(MyInputBox("Anzahl der zu inventierenden Artikel:", "PermanentInventur", "50"))
'    If (h$ = "") Then
'        Call DefErrPop: Exit Sub
'    End If
'
'    If (Val(h$) > 0) Then
'        Exit Do
'    End If
'Loop
'AnzDS = Val(h$)
'
'Do
'    h$ = Trim(MyInputBox("Lagercode der zu inventierenden Artikel:", "PermanentInventur", "(alle Lagercodes)"))
'    If (h$ = "") Then
'        Call DefErrPop: Exit Sub
'    End If
'
'    If (h$ = "(alle Lagercodes)") Then
'        SollLac = ""
'        Exit Do
'    ElseIf (Len(h$) = 1) Then
'        SollLac = h$
'        Exit Do
'    End If
'Loop
'
'Call StartAnimation(Me, "Ausdruck wird erstellt ...")
'
''BezugTitel$ = "Permanent-Inventur"
'
'AnzDruckSpalten% = 9
'ReDim DruckSpalte(AnzDruckSpalten% - 1)
'With DruckSpalte(0)
'    .Titel = "Pzn"
'    .TypStr = String$(8, "9")
'    .Ausrichtung = "L"
'End With
'With DruckSpalte(1)
'    .Titel = "Artikel"
'    .TypStr = String$(28, "X")
'    .Ausrichtung = "L"
'End With
'With DruckSpalte(2)
'    .Titel = ""
'    .TypStr = String$(6, "X")
'    .Ausrichtung = "R"
'End With
'With DruckSpalte(3)
'    .Titel = ""
'    .TypStr = String$(4, "X")
'    .Ausrichtung = "L"
'End With
'With DruckSpalte(4)
'    .Titel = "l.LieferDat"
'    .TypStr = String$(8, "9")
'    .Ausrichtung = "L"
'End With
'With DruckSpalte(5)
'    .Titel = "Verfall"
'    .TypStr = String$(6, "9")
'    .Ausrichtung = "R"
'End With
'With DruckSpalte(6)
'    'Avp
'    .Titel = "Avp"
'    .TypStr = String$(8, "9")
'    .Ausrichtung = "R"
'End With
'With DruckSpalte(7)
'    .Titel = "Lac"
'    .TypStr = String$(3, "X")
'    .Ausrichtung = "Z"
'End With
'With DruckSpalte(8)
'    .Titel = "POS"
'    .TypStr = String$(6, "9")
'    .Ausrichtung = "R"
'End With
''With DruckSpalte(9)
''    .Titel = ""
''    .TypStr = String$(7, "9")
''    .Ausrichtung = "R"
''End With
'
'Call InitDruckZeile(True)
''DruckFontSize% = 10
'
'If (para.Land = "D") Then
'    iKeyLen% = 38
'Else
'    iKeyLen% = 35   '10
'End If
'
'IniKey(0) = "LastKey"
'IniKey(1) = "LastRecno"
'If (SollLac <> "") Then
'    IniKey(0) = IniKey(0) + "_" + SollLac
'    IniKey(1) = IniKey(1) + "_" + SollLac
'End If
'
'h$ = Space$(50)
'l& = GetPrivateProfileString("PermanentInventur", IniKey(0), h$, h$, 51, INI_DATEI)
'AltKey = Left$(h$, l&)
'
'h$ = "00000"
'l& = GetPrivateProfileString("PermanentInventur", IniKey(1), h$, h$, 6, INI_DATEI)
'h$ = Left$(h$, l&)
'AltRecno = Val(h$)
'
'DruckSeite% = 0
'ErstZeile = True
'
'If (AltRecno = 0) Then
'    FabsErrf% = ast.IndexFirst(1, FabsRecno&)
'Else
'    FabsErrf% = ast.IndexNext(1, AltRecno&, AltKey$, FabsRecno&)
'    If (FabsErrf% = 15) Then
'        FabsErrf% = ast.IndexFirst(1, FabsRecno&)
'    End If
'End If
'OrgRecno = FabsRecno
'
'h2$ = "Permanent-Inventur"
'If (SollLac <> "") Then
'    h2 = h2 + ", Lagercode " + SollLac
'End If
'
'i% = 0
'Do
'    If (FabsErrf% <> 0) Then
'        Exit Do
'    End If
'
'    AltRecno& = FabsRecno&
'    AltKey$ = GetLastKey(iKeyLen)
'
'    ast.GetRecord (FabsRecno + 1)
'    pzn$ = ast.pzn
'
'    If (SollLac = "") Or (ast.Lac = SollLac) Then
'        FabsErrf% = ass.IndexSearch(0, pzn, FabsRecno&)
'        If (FabsErrf% = 0) Then
'            ass.GetRecord (FabsRecno& + 1)
'
'            If (ErstZeile%) Then
'                Call DruckKopf(h2$)
'                ErstZeile% = 0
'            End If
'
'            h$ = pzn
'            h$ = h$ + vbTab + ast.kurz
'            h$ = h$ + vbTab + ast.meng
'            h$ = h$ + vbTab + ast.meh
'            If (ass.lld > 0) Then
'                h$ = h$ + vbTab + sDate(ass.lld)
'            Else
'                h$ = h$ + vbTab
'            End If
'
'            abl% = ass.abl2
'            If (abl <= 0) Then
'                abl = ass.abl1
'            ElseIf (ass.abl1 > 0) And (ass.abl1 < abl) Then
'                abl = ass.abl1
'            End If
'
'            If (abl% > 0) Then
'                h$ = h$ + vbTab + Right$(sDate(abl%), 4)
'            Else
'                h$ = h$ + vbTab
'            End If
'
'            h$ = h$ + vbTab + Format(ast.avp, "0.00")
'            h$ = h$ + vbTab + ast.Lac + ass.Lac2
'            h$ = h$ + vbTab + Format(ass.poslag, "0")
'            h$ = h$ + vbTab
'
'            Call DruckZeile(h$)
'            If (i% Mod 3 = 2) Then
'                Printer.CurrentY = Printer.CurrentY + 60
'            End If
'
'            If (Printer.CurrentY > Printer.ScaleHeight - 1100) Then
'                Call DruckFuss
'                Call DruckKopf(h2$)
'            End If
'
'            i% = i% + 1
'            If (i% >= AnzDS) Then
'                Exit Do
'            End If
'        End If
'    End If
'
'    FabsErrf% = ast.IndexNext(1, AltRecno&, AltKey$, FabsRecno&)
'
'    If (FabsErrf% = 15) Then
'        FabsErrf% = ast.IndexFirst(1, FabsRecno&)
'    End If
'    If (FabsErrf% = 0) And (FabsRecno = OrgRecno) Then
'        Exit Do
'    End If
'Loop
'
'l& = WritePrivateProfileString("PermanentInventur", IniKey(0), AltKey$, INI_DATEI)
'l& = WritePrivateProfileString("PermanentInventur", IniKey(1), Str$(AltRecno), INI_DATEI)
'
'If (ErstZeile% = 0) Then
'    Call DruckFuss(False)
'    Printer.EndDoc
'End If
'
'Call StopAnimation(Me)
'
'Call DefErrPop
'End Sub
'Sub PermanentInventur()
''DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
'Call DefErrFnc("PermanentInventur")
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
'Dim i%, AnzDS%, ErstZeile%, iKeyLen%, abl%
'Dim AltRecno&, OrgRecno&, l&
'Dim AltKey$, h$, h2$, pzn$, SollLac$, IniKey$(1), OrgKey$
'
'Do
'    h$ = Trim(MyInputBox("Anzahl der zu inventierenden Artikel:", "PermanentInventur", "50"))
'    If (h$ = "") Then
'        Call DefErrPop: Exit Sub
'    End If
'
'    If (Val(h$) > 0) Then
'        Exit Do
'    End If
'Loop
'AnzDS = Val(h$)
'
'Do
'    h$ = Trim(MyInputBox("Lagercode der zu inventierenden Artikel:", "PermanentInventur", "(alle Lagercodes)"))
'    If (h$ = "") Then
'        Call DefErrPop: Exit Sub
'    End If
'
'    If (h$ = "(alle Lagercodes)") Then
'        SollLac = ""
'        Exit Do
'    ElseIf (Len(h$) = 1) Then
'        SollLac = h$
'        Exit Do
'    End If
'Loop
'
'Call StartAnimation(Me, "Ausdruck wird erstellt ...")
'
''BezugTitel$ = "Permanent-Inventur"
'
'AnzDruckSpalten% = 9
'ReDim DruckSpalte(AnzDruckSpalten% - 1)
'With DruckSpalte(0)
'    .Titel = "Pzn"
'    .TypStr = String$(8, "9")
'    .Ausrichtung = "L"
'End With
'With DruckSpalte(1)
'    .Titel = "Artikel"
'    .TypStr = String$(28, "X")
'    .Ausrichtung = "L"
'End With
'With DruckSpalte(2)
'    .Titel = ""
'    .TypStr = String$(6, "X")
'    .Ausrichtung = "R"
'End With
'With DruckSpalte(3)
'    .Titel = ""
'    .TypStr = String$(4, "X")
'    .Ausrichtung = "L"
'End With
'With DruckSpalte(4)
'    .Titel = "l.LieferDat"
'    .TypStr = String$(8, "9")
'    .Ausrichtung = "L"
'End With
'With DruckSpalte(5)
'    .Titel = "Verfall"
'    .TypStr = String$(6, "9")
'    .Ausrichtung = "R"
'End With
'With DruckSpalte(6)
'    'Avp
'    .Titel = "Avp"
'    .TypStr = String$(8, "9")
'    .Ausrichtung = "R"
'End With
'With DruckSpalte(7)
'    .Titel = "Lac"
'    .TypStr = String$(3, "X")
'    .Ausrichtung = "Z"
'End With
'With DruckSpalte(8)
'    .Titel = "POS"
'    .TypStr = String$(6, "9")
'    .Ausrichtung = "R"
'End With
''With DruckSpalte(9)
''    .Titel = ""
''    .TypStr = String$(7, "9")
''    .Ausrichtung = "R"
''End With
'
'Call InitDruckZeile(True)
''DruckFontSize% = 10
'
'If (para.Land = "D") Then
'    iKeyLen% = 38
'Else
'    iKeyLen% = 35   '10
'End If
'
'IniKey(0) = "LastKey"
'IniKey(1) = "LastRecno"
'If (SollLac <> "") Then
'    IniKey(0) = IniKey(0) + "_" + SollLac
'    IniKey(1) = IniKey(1) + "_" + SollLac
'End If
'
'h$ = Space$(50)
'l& = GetPrivateProfileString("PermanentInventur", IniKey(0), h$, h$, 51, INI_DATEI)
'AltKey = Trim(Left$(h$, l&))
'If (AltKey = "") Then
'    AltKey = " "
'End If
'OrgKey = AltKey
'
''h$ = "00000"
''l& = GetPrivateProfileString("PermanentInventur", IniKey(1), h$, h$, 6, INI_DATEI)
''h$ = Left$(h$, l&)
''AltRecno = Val(h$)
'
'DruckSeite% = 0
'ErstZeile = True
'
'h2$ = "Permanent-Inventur"
'If (SollLac <> "") Then
'    h2 = h2 + ", Lagercode " + SollLac
'End If
'
'If (Artikel.SqlServerDB) Then
'    SQLStr$ = "SELECT TOP(" + CStr(AnzDS) + ")* FROM " + "Artikel" + " WHERE SortierName>'" + AltKey + "'"
'Else
'    SQLStr$ = "SELECT TOP " + CStr(AnzDS) + " * FROM " + "Artikel" + " WHERE SortierName>'" + AltKey + "'"
'End If
'SQLStr = SQLStr + " AND LagerKz<>0"
'If (SollLac <> "") Then
'    SQLStr = SQLStr + " AND Lac='" + SollLac + "'"
'End If
'SQLStr = SQLStr + " ORDER BY SortierName"
'On Error Resume Next
'ArtikelRec.Close
'Err.Clear
'On Error GoTo DefErr
'ArtikelRec.Open SQLStr, Artikel.ActiveConn
'
'i% = 0
'Do
'    If (ArtikelRec.EOF) Then
'        AltKey = " "
'        If (Artikel.SqlServerDB) Then
'            SQLStr$ = "SELECT TOP(" + CStr(AnzDS) + ")* FROM " + "Artikel" + " WHERE SortierName>'" + AltKey + "'"
'        Else
'            SQLStr$ = "SELECT TOP " + CStr(AnzDS) + " * FROM " + "Artikel" + " WHERE SortierName>'" + AltKey + "'"
'        End If
'        SQLStr = SQLStr + " AND LagerKz<>0"
'        If (SollLac <> "") Then
'            SQLStr = SQLStr + " AND Lac='" + SollLac + "'"
'        End If
'        SQLStr = SQLStr + " ORDER BY SortierName"
'        On Error Resume Next
'        ArtikelRec.Close
'        Err.Clear
'        On Error GoTo DefErr
'        ArtikelRec.Open SQLStr, Artikel.ActiveConn
'    End If
'
'    AltKey$ = ArtikelRec!SortierName
'    Call Artikel.DB2DOS(ArtikelRec)
'
'    If (AltKey = OrgKey) Then
'        Exit Do
'    End If
'
'    pzn$ = ast.pzn
'
''    If (SollLac = "") Or (ast.Lac = SollLac) Then
'        If (ErstZeile%) Then
'            Call DruckKopf(h2$)
'            ErstZeile% = 0
'        End If
'
'        h$ = pzn
'        h$ = h$ + vbTab + ast.kurz
'        h$ = h$ + vbTab + ast.meng
'        h$ = h$ + vbTab + ast.meh
'        If (ass.lld > 0) Then
'            h$ = h$ + vbTab + sDate(ass.lld)
'        Else
'            h$ = h$ + vbTab
'        End If
'
'        abl% = ass.abl2
'        If (abl <= 0) Then
'            abl = ass.abl1
'        ElseIf (ass.abl1 > 0) And (ass.abl1 < abl) Then
'            abl = ass.abl1
'        End If
'
'        If (abl% > 0) Then
'            h$ = h$ + vbTab + Right$(sDate(abl%), 4)
'        Else
'            h$ = h$ + vbTab
'        End If
'
'        h$ = h$ + vbTab + Format(ast.avp, "0.00")
'        h$ = h$ + vbTab + ast.Lac + ass.Lac2
'        h$ = h$ + vbTab + Format(ass.poslag, "0")
'        h$ = h$ + vbTab
'
'        Call DruckZeile(h$)
'        If (i% Mod 3 = 2) Then
'            Printer.CurrentY = Printer.CurrentY + 60
'        End If
'
'        If (Printer.CurrentY > Printer.ScaleHeight - 1100) Then
'            Call DruckFuss
'            Call DruckKopf(h2$)
'        End If
'
'        i% = i% + 1
'        If (i% >= AnzDS) Then
'            Exit Do
'        End If
''    End If
'
'    ArtikelRec.MoveNext
'Loop
'
'l& = WritePrivateProfileString("PermanentInventur", IniKey(0), AltKey$, INI_DATEI)
''l& = WritePrivateProfileString("PermanentInventur", IniKey(1), Str$(AltRecno), INI_DATEI)
'
'If (ErstZeile% = 0) Then
'    Call DruckFuss(False)
'    Printer.EndDoc
'End If
'
'Call StopAnimation(Me)
'
'Call DefErrPop
'End Sub

Private Function LagerCheck%()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("LagerCheck%")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
Select Case DefErrAnswer(Err.Source, Err.Number, Err.Description, DefErrModul)
Case vbRetry
  Resume
Case vbIgnore
  Resume Next
End Select
End
DefErrEnd:
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Dim i%, j%, sum%, MitPruefung%, GesAnz%

LagerCheck = 0

With flxStammdaten6(0)
    If ((para.Newline) And Not (nlcmdF8.Enabled)) Or ((para.Newline = 0) And Not (cmdF8.Enabled)) Then
        For i% = 1 To 3
            sum = 0
            For j% = 2 To 5
                sum = sum + xVal(.TextMatrix(i, j))
            Next j
            .TextMatrix(i, 1) = CStr(sum)
        Next i%
               
        For j% = 2 To 5
            If (xVal(.TextMatrix(2, j)) > 0) And (xVal(.TextMatrix(2, j)) >= xVal(.TextMatrix(1, j))) Then
                tabStammdaten.Tab = 5
                .row = 2
                .col = j%
                .SetFocus
                Call MessageBox("Mindestbestand muss KLEINER sein als Max.Lagerplatz")
                Call DefErrPop: Exit Function
            End If
            If (xVal(.TextMatrix(3, j)) > xVal(.TextMatrix(1, j))) Then
                tabStammdaten.Tab = 5
                .row = 3
                .col = j%
                .SetFocus
                Call MessageBox("Aktueller Lagerstand muss KLEINER ODER GLEICH sein als Max.Lagerplatz")
                Call DefErrPop: Exit Function
            End If
            If (xVal(.TextMatrix(1, j)) > 0) And (xVal(.TextMatrix(3, j)) > xVal(txtStammdaten3(13).text)) Then
                tabStammdaten.Tab = 5
                .row = 3
                .col = j%
                .SetFocus
                Call MessageBox("Aktueller Lagerstand muss KLEINER ODER GLEICH sein als Gesamt-Lagerstand")
                Call DefErrPop: Exit Function
            End If
        Next j
    Else
'        If (LagerId = LAGER_VK_PLÄTZE) Then
            MitPruefung = True
'        Else
'            j% = 1
'            MitPruefung = (xVal(.TextMatrix(1, j)) > 0) Or (xVal(.TextMatrix(2, j)) > 0)
'        End If
        
        For j% = 1 To 1
            If (MitPruefung) Then
                If (xVal(.TextMatrix(2, j)) > 0) And (xVal(.TextMatrix(2, j)) >= xVal(.TextMatrix(1, j))) Then
                    tabStammdaten.Tab = 5
                    .row = 2
                    .col = j%
                    .SetFocus
                    Call MessageBox("Mindestbestand muss KLEINER sein als Max.Lagerplatz")
                    Call DefErrPop: Exit Function
                End If
                If (xVal(.TextMatrix(3, j)) > xVal(.TextMatrix(1, j))) Then
                    tabStammdaten.Tab = 5
                    .row = 3
                    .col = j%
                    .SetFocus
                    Call MessageBox("Aktueller Lagerstand muss KLEINER ODER GLEICH sein als Max.Lagerplatz")
                    Call DefErrPop: Exit Function
                End If
            End If
            If (xVal(.TextMatrix(1, j)) > 0) And (xVal(.TextMatrix(3, j)) > xVal(txtStammdaten3(13).text)) Then
                tabStammdaten.Tab = 5
                .row = 3
                .col = j%
                .SetFocus
                Call MessageBox("Aktueller Lagerstand muss KLEINER ODER GLEICH sein als Gesamt-Lagerstand")
                Call DefErrPop: Exit Function
            End If
        Next j
    End If
    
    GesAnz = Val(.TextMatrix(3, 1))
End With

With flxStammdaten6(1)
    For j% = 1 To (.Cols - 1)
        MitPruefung = (xVal(.TextMatrix(1, j)) > 0) Or (xVal(.TextMatrix(2, j)) > 0)
            
        If (MitPruefung) Then
            If (xVal(.TextMatrix(2, j)) > 0) And (xVal(.TextMatrix(2, j)) >= xVal(.TextMatrix(1, j))) Then
                tabStammdaten.Tab = 5
                .row = 2
                .col = j%
                .SetFocus
                Call MessageBox("Mindestbestand muss KLEINER sein als Max.Lagerplatz")
                Call DefErrPop: Exit Function
            End If
            If (xVal(.TextMatrix(3, j)) > xVal(.TextMatrix(1, j))) Then
                tabStammdaten.Tab = 5
                .row = 3
                .col = j%
                .SetFocus
                Call MessageBox("Aktueller Lagerstand muss KLEINER ODER GLEICH sein als Max.Lagerplatz")
                Call DefErrPop: Exit Function
            End If
        End If
        If (xVal(.TextMatrix(1, j)) > 0) And (xVal(.TextMatrix(3, j)) > xVal(txtStammdaten3(13).text)) Then
            tabStammdaten.Tab = 5
            .row = 3
            .col = j%
            .SetFocus
            Call MessageBox("Aktueller Lagerstand muss KLEINER ODER GLEICH sein als Gesamt-Lagerstand")
            Call DefErrPop: Exit Function
        End If
    
        If (MitPruefung) Or (xVal(.TextMatrix(3, j)) > 0) Then
            GesAnz = GesAnz + Val(.TextMatrix(3, j))
            If (GesAnz > xVal(txtStammdaten3(13).text)) Then
                tabStammdaten.Tab = 5
                .row = 3
                .col = 1
                .SetFocus
                Call MessageBox("Summe aller Lager muss KLEINER ODER GLEICH sein als Gesamt-Lagerstand")
                Call DefErrPop: Exit Function
            End If
        End If
    Next j
End With


LagerCheck = True

Call DefErrPop
End Function

'Function KompletterLagerName$(Id&)
''DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
'Call DefErrFnc("KompletterLagerName$")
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
'Dim lId&
'Dim ret$
'Dim lRec As Recordset
'
'ret$ = ""
'lId = Id
'
''If (lId = LAGER_VK_PLÄTZE) Then
''    ret = "Vk-Plätze"
''ElseIf (lId = LAGER_FILIALE) Then
''    ret = "Filiale"
''ElseIf (lId = LAGER_AUTOMAT) Then
''    ret = "Automaten-Lager"
''Else
'    Do
'        SQLStr = "SELECT * FROM Lager WHERE Id=" + CStr(lId)
'        Set lRec = LagerDB.OpenRecordset(SQLStr)
'        If (lRec.EOF) Then
'            Exit Do
'        End If
'
'        If (ret <> "") Then
''            ret = " / " + ret
'            ret = vbCr + ret
'        End If
'        ret = Trim(lRec!Bezeichnung) + ret
'
'        lId = lRec!ParentId
'        If (lId = 0) Then
'            Exit Do
'        End If
'    Loop
''End If
'
'KompletterLagerName = ret
'
'Call DefErrPop
'End Function

'Private Sub ShowPopupMenu(x!, y!)
''DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
'Call DefErrFnc("ShowPopupMenu")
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
'Dim i%, j%, wi%, MaxWi%
'Dim h$
'
''Call DefErrPop: Exit Sub
'
'AnzPopupButtons = 8
'ActPopupInd% = 0    'TabInd%
'
''Teurer/Billiger werdende Artikel
'
'j% = 0
'For i% = 0 To 3
'    If (i% = 1) Then
'    Else
'        With PopupButtons(j)
'            .Caption = mnuDateiInd(i%).Caption
'            .Enabled = mnuDateiInd(i%).Enabled
'            .AddY = 90
'        End With
'        j = j + 1
'    End If
'Next i%
'
'With PopupButtons(3)
'    .Caption = mnuBearbeitenInd(MENU_SF4).Caption
'    .Enabled = mnuBearbeitenInd(MENU_SF4).Enabled
'    .AddY = 90
'End With
'
'With PopupButtons(4)
'    .Caption = mnuBearbeitenInd(MENU_F7).Caption
'    .Enabled = mnuBearbeitenInd(MENU_F7).Enabled
'    .AddY = 90
'End With
'
'j = 5
'For i% = 0 To 3
'    If (i = 2) Then
'    Else
'        With PopupButtons(j)
'            .Caption = mnuDruckenInd(i).Caption
'            .Enabled = mnuDruckenInd(i).Enabled
'            .AddY = 90
'        End With
'        j = j + 1
'    End If
'Next i
'
'With picPopUp
'    .AutoRedraw = True
'    .Width = Screen.Width / 2
'    .Height = Screen.Height * 3 / 4
'
'    .Font.Size = flxarbeit(0).FontSize + 2
'
'    MaxWi% = 0
'    For i% = 0 To (AnzPopupButtons - 1)
'        wi% = .TextWidth(Trim(PopupButtons(i).Caption))
'        If (wi% > MaxWi%) Then
'            MaxWi% = wi%
'        End If
'    Next i%
'    PopupButtonWidth = MaxWi + 900
'    PopupButtonHeight = 2 * .TextHeight("Äg")
'
'    PopupStartX = 600
'    PopupStartY = 810
'
'    PopupButtons(0).TopY = PopupStartY
'    For i% = 1 To (AnzPopupButtons - 1)
'        With PopupButtons(i%)
'            .TopY = PopupButtons(i% - 1).TopY + PopupButtonHeight
'            If (.AddY = 0) Then
'                .TopY = .TopY + 360
'            Else
'                .TopY = .TopY + .AddY
'            End If
'        End With
'    Next i%
'
'    .DrawStyle = 6
'    .DrawWidth = 1
'    .FillColor = vbWhite
'    .FillStyle = 0
'    For i% = 0 To (AnzPopupButtons - 1)
'        Call PaintButton(i%, vbButtonFace)
'    Next i%
'
'    .Width = PopupButtonWidth + 1200
'    .Height = PopupButtons(AnzPopupButtons - 1).TopY + PopupButtonHeight + 600
'
'    h$ = "Auswahl der Programmfunktionen:"
'    .CurrentX = (.Width - .TextWidth(h$)) / 2
'    .CurrentY = 120
'    picPopUp.Print h$;
'
''    .Left = x '\ Screen.TwipsPerPixelX
''    .Top = Y '\ Screen.TwipsPerPixelY
'    .Left = (Me.ScaleWidth - .Width) / 2
'    .Top = (Me.ScaleHeight - .Height) / 2
''    RoundRect .hdc, 0, 0, .Width / Screen.TwipsPerPixelX, .Height / Screen.TwipsPerPixelY, 50, 50
'
'    .Visible = True
'    .SetFocus
'
''    bColor& = GetPixel(picBack.hdc, picBack.ScaleX(.Left + .Width + 300, picBack.ScaleMode, vbPixels), picBack.ScaleY(.Top + 15, picBack.ScaleMode, vbPixels))
'End With
'ActPopupInd% = 0    'TabInd
'Call PaintButton(ActPopupInd, vbBlue)
'InButton = True
'
'PopUpErg% = -1
'
'Call DefErrPop
'End Sub

Private Sub ShowPopupMenu(MenuInd%, Optional MitSetFocus% = True)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("ShowPopupMenu")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
Select Case DefErrAnswer(Err.Source, Err.Number, Err.Description, DefErrModul)
Case vbRetry
  Resume
Case vbIgnore
  Resume Next
End Select
End
DefErrEnd:
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Dim i%, j%, wi%, MaxWi%, ind%
Dim l&, ret&, X&, y&
Dim h$, Key$
Dim brush As Long
Dim old_brush As Long
Dim pt(1 To 3) As POINTAPI

'Call DefErrPop: Exit Sub
    
AnzPopupButtons = 8
ActPopupInd% = 0    'TabInd%

j% = 0
For i% = 0 To 3
    If (i% = 1) Then
    Else
        With PopupButtons(j)
            .Caption = mnuDateiInd(i%).Caption
            .Enabled = mnuDateiInd(i%).Enabled
            .AddY = 90
        End With
        j = j + 1
    End If
Next i%

With PopupButtons(3)
    .Caption = mnuBearbeitenInd(MENU_SF4).Caption
    .Enabled = mnuBearbeitenInd(MENU_SF4).Enabled
    .AddY = 90
End With

With PopupButtons(4)
    .Caption = mnuBearbeitenInd(MENU_F7).Caption
    .Enabled = mnuBearbeitenInd(MENU_F7).Enabled
    .AddY = 90
End With

j = 5
For i% = 0 To 3
    If (i = 2) Then
    Else
        With PopupButtons(j)
            .Caption = mnuDruckenInd(i).Caption
            .Enabled = mnuDruckenInd(i).Enabled
            .AddY = 90
        End With
        j = j + 1
    End If
Next i


With picPopUp
    Set picPopUp.Picture = Nothing
    .AutoRedraw = True
    .Width = Screen.Width / 2
    .Height = Screen.Height * 3 / 4
    .Cls
    
    .FontName = "Verdana"
    If (wpara.FaktorY >= 1) Then
        .FontSize = 10
    Else
        .FontSize = 8
    End If
'    .Font.size = flxarbeit(0).FontSize + 2
    
    MaxWi% = TextWidth(String(25, "X"))
    For i% = 0 To (AnzPopupButtons - 1)
        wi% = .TextWidth(Trim(PopupButtons(i).Caption))
        If (wi% > MaxWi%) Then
            MaxWi% = wi%
        End If
    Next i%
    PopupButtonWidth = MaxWi + 900 * wpara.FaktorX
    PopupButtonHeight = 2 * .TextHeight("Äg")
    
    PopupStartX = 600 * wpara.FaktorX
    PopupStartY = 810 * wpara.FaktorY
    
    PopupButtons(0).TopY = PopupStartY
    For i% = 1 To AnzPopupButtons
        With PopupButtons(i%)
            .TopY = PopupButtons(i% - 1).TopY + PopupButtonHeight
            If (.AddY = 0) Then
                .TopY = .TopY + 90
            Else
                .TopY = .TopY + .AddY
            End If
        End With
    Next i%
    
    .Width = PopupButtonWidth + 1200 * wpara.FaktorX
    .Height = PopupButtons(AnzPopupButtons - 1).TopY + PopupButtonHeight + 600 * wpara.FaktorY
'    Call setRoundCorners(picPopUp, 20)
'    Call wpara.ControlBorderless(picPopUp, -1)
    SetWindowRgn .hWnd, CreateRoundRectRgn(2, 2, .Width / Screen.TwipsPerPixelX - 4, .Height / Screen.TwipsPerPixelY - 4, 20, 20), True
   
    Call wpara.FillGradient(picPopUp, 0, 0, .ScaleWidth / Screen.TwipsPerPixelX, (.ScaleHeight) / Screen.TwipsPerPixelY, RGB(162, 105, 98), RGB(135, 62, 51))
    
    If (wpara.FaktorY >= 1) Then
        .FontSize = 9
    Else
        .FontSize = 8
    End If
    
    h$ = "Auswahl der Programmfunktionen:"
    .CurrentX = PopupStartX
    .CurrentY = 420 * wpara.FaktorY
    .ForeColor = vbWhite
    picPopUp.Print h$;

    .DrawStyle = 6
    .DrawWidth = 1
    .FillColor = vbWhite
    .FillStyle = 0
    For i% = 0 To (AnzPopupButtons - 1)
        Call PaintButton(i%, vbButtonFace)
    Next i%
    y = PopupButtons(AnzPopupButtons).TopY '+ PopupButtonHeight + 90
    picPopUp.Line (PopupStartX, y)-(PopupStartX + PopupButtonWidth, y), RGB(150, 150, 150)
    
    .Left = (Me.ScaleWidth - .Width) / 2
    .Top = (Me.ScaleHeight - .Height) / 2
    
    Set picPopUp.Picture = picPopUp.Image
    
    .Visible = True
    If (MitSetFocus) Then
        .SetFocus
    End If
    
'    bColor& = GetPixel(picBack.hdc, picBack.ScaleX(.Left + .Width + 300, picBack.ScaleMode, vbPixels), picBack.ScaleY(.Top + 15, picBack.ScaleMode, vbPixels))

'
''    FloodFill picBack.hdc, pt(1).X + 10, pt(1).Y + 30, RGB(135, 62, 51)
''    SetPixel picBack.hdc, pt(1).X + 10, pt(1).Y + 30, RGB(135, 62, 51)
    picBack(0).Refresh
End With

ActPopupInd% = 0    'TabInd
Call PaintButton(ActPopupInd, vbBlue)
InButton = True

PopUpErg% = -1

Call DefErrPop
End Sub

'Private Sub PaintButton(ind%, iColor&)
''DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
'Call DefErrFnc("PaintButton")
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
'Dim ind2%, x1%, y1%, x2%, y2%
'Dim lColor&
'Dim h$
'
'With picPopUp
'    lColor = .ForeColor
'    If (PopupButtons(ind).Enabled = False) Then
'        .ForeColor = vbGrayText
'    End If
'
'    If (ind = ActPopupInd) Then
'        iColor = vbHighlight
'        .ForeColor = vbWhite
'    Else
'        iColor = vbButtonFace
'    End If
'    .FillColor = iColor&
'
'    x1 = PopupStartX
'    y1 = PopupStartY
'    If (ind > 0) Then
'        y1 = y1 + ind% * (PopupButtonHeight + 300)
'    End If
'    y1 = PopupButtons(ind).TopY
'
'    RoundRect .hdc, x1 / Screen.TwipsPerPixelX, y1 / Screen.TwipsPerPixelY, (x1 + PopupButtonWidth) / Screen.TwipsPerPixelX, (y1 + PopupButtonHeight) / Screen.TwipsPerPixelY, 30, 30
'
'    h$ = Trim(PopupButtons(ind).Caption)
'    x2 = (PopupButtonWidth - .TextWidth(h$)) / 2
'    y2 = (PopupButtonHeight - .TextHeight("Äg")) / 2
'    .CurrentX = x1 + x2
'    .CurrentY = y1 + y2
'
''    picPopUp.Print h$;
'
'
'    ind2% = InStr(h$, "&")
'
'    .Font.Underline = False
'    picPopUp.Print Left$(h$, ind2% - 1);
'
'    .Font.Underline = True
'    picPopUp.Print Mid$(h$, ind2% + 1, 1);
'
'    .Font.Underline = False
'    picPopUp.Print Mid$(h$, ind2% + 2)
'
'    .ForeColor = lColor
'End With
'
'Call DefErrPop
'End Sub

Private Sub PaintButton(ind%, iColor&)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("PaintButton")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
Select Case DefErrAnswer(Err.Source, Err.Number, Err.Description, DefErrModul)
Case vbRetry
  Resume
Case vbIgnore
  Resume Next
End Select
End
DefErrEnd:
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Dim ind2%, x1%, y1%, x2%, Y2%
Dim lColor&
Dim h$

With picPopUp
    x1 = PopupStartX
    y1 = PopupButtons(ind).TopY
    Y2 = PopupButtons(ind + 1).TopY
    
    .DrawWidth = 1
    
    lColor = RGB(150, 150, 150)
    
    If (iColor = vbBlue) Then
        picPopUp.Line (x1, y1)-(x1 + PopupButtonWidth, Y2), lColor, BF
        Call wpara.FillGradient(picPopUp, x1 / Screen.TwipsPerPixelX + 1, y1 / Screen.TwipsPerPixelY + 1, (x1 + PopupButtonWidth) / Screen.TwipsPerPixelX - 1, Y2 / Screen.TwipsPerPixelY - 1, RGB(155, 82, 71), RGB(121, 55, 47))
    Else
        picPopUp.Line (x1, y1)-(x1 + PopupButtonWidth, y1), lColor
    End If
    
    .ForeColor = vbWhite

    If (wpara.FaktorY >= 1) Then
        .FontSize = 11
    Else
        .FontSize = 9
    End If
    
    h$ = Trim(PopupButtons(ind).Caption)
    x2 = (PopupButtonWidth - .TextWidth(h$)) / 2
    Y2 = (PopupButtonHeight - .TextHeight("Äg")) / 2
    .CurrentX = x1 + 300 * wpara.FaktorX '+ x2
    .CurrentY = y1 + Y2
    
    ind2% = InStr(h$, "&")

    .Font.Underline = False
    picPopUp.Print Left$(h$, ind2% - 1);

    .Font.Underline = True
    picPopUp.Print Mid$(h$, ind2% + 1, 1);

    .Font.Underline = False
    picPopUp.Print Mid$(h$, ind2% + 2)
End With

Call DefErrPop
End Sub

Private Sub picPopUp_MouseMove(Button As Integer, Shift As Integer, X As Single, y As Single)
'Private Sub picPopup_Click()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("picPopup_MouseMove")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
Select Case DefErrAnswer(Err.Source, Err.Number, Err.Description, DefErrModul)
Case vbRetry
  Resume
Case vbIgnore
  Resume Next
End Select
End
DefErrEnd:
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Dim i%, y1%, NeuInd%

InButton = False
NeuInd = ActPopupInd
If (X >= PopupStartX) And (X <= PopupStartX + PopupButtonWidth) Then
    For i% = 0 To (AnzPopupButtons - 1)
        With PopupButtons(i%)
            If (.Enabled) Then
                y1 = PopupButtons(i%).TopY
                If (y >= y1) And (y <= y1 + PopupButtonHeight) Then
                    NeuInd% = i%
                    InButton = True
                    Exit For
                End If
            End If
        End With
    Next i%
End If
    
If (NeuInd <> ActPopupInd) Then
    ActPopupInd = NeuInd
    
    picPopUp.Cls
    Call PaintButton(ActPopupInd, vbBlue)
    
'    For i% = 0 To (AnzPopupButtons - 1)
'        Call PaintButton(i%, vbBlue)
'    Next i%
End If
    
Call DefErrPop
End Sub

Private Sub picPopUp_Click()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("picPopUp_Click")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
Select Case DefErrAnswer(Err.Source, Err.Number, Err.Description, DefErrModul)
Case vbRetry
  Resume
Case vbIgnore
  Resume Next
End Select
End
DefErrEnd:
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!

picPopUp.Cls

If (InButton) Then
    PopUpErg = ActPopupInd
    picPopUp.Visible = False
End If

Call DefErrPop
End Sub

Private Sub picPopUp_KeyDown(KeyCode As Integer, Shift As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("picPopUp_KeyDown")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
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
    
If (KeyCode = vbKeyDown) Then
    For i% = 0 To (AnzPopupButtons - 1)
        ActPopupInd = (ActPopupInd + 1) Mod AnzPopupButtons
        If (PopupButtons(ActPopupInd%).Enabled) Then
            Exit For
        End If
    Next i%
    
'    For i% = 0 To (AnzPopupButtons - 1)
'        If (i% <> ActPopupInd) Then
'            Call PaintButton(i%, vbButtonFace)
'        End If
'    Next i%
'    Call PaintButton(ActPopupInd, vbBlue)
'    For i% = 0 To (AnzPopupButtons - 1)
'        Call PaintButton(i%, vbBlue)
'    Next i%
    
    picPopUp.Cls
    Call PaintButton(ActPopupInd, vbBlue)
    
ElseIf (KeyCode = vbKeyUp) Then
    For i% = 0 To (AnzPopupButtons - 1)
        ActPopupInd = (ActPopupInd - 1)
        If (ActPopupInd < 0) Then
            ActPopupInd = (AnzPopupButtons - 1)
        End If
        If (PopupButtons(ActPopupInd%).Enabled) Then
            Exit For
        End If
    Next i%
    
'    For i% = 0 To (AnzPopupButtons - 1)
'        Call PaintButton(i%, vbBlue)
'    Next i%
    
    picPopUp.Cls
    Call PaintButton(ActPopupInd, vbBlue)

End If

Call DefErrPop
End Sub

Private Sub picPopUp_KeyPress(KeyAscii As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("picPopUp_KeyPress")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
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
    
gef% = 0
ch$ = "&" + UCase(Chr$(KeyAscii))
For i% = 0 To (AnzPopupButtons - 1)
    If (InStr(UCase(PopupButtons(i%).Caption), ch$) > 0) Then
        If (PopupButtons(i%).Enabled) Then
            ActPopupInd = i%
            gef% = True
            Exit For
        End If
    End If
Next i%

If (gef%) Then
'    For i% = 0 To (AnzPopupButtons - 1)
'        Call PaintButton(i%, vbBlue)
'    Next i%
'    cmdOk(0).Value = True
    
    PopUpErg = ActPopupInd
    picPopUp.Visible = False
End If

Call DefErrPop
End Sub

Private Sub picPopUp_LostFocus()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("picPopUp_LostFocus")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
Select Case DefErrAnswer(Err.Source, Err.Number, Err.Description, DefErrModul)
Case vbRetry
  Resume
Case vbIgnore
  Resume Next
End Select
End
DefErrEnd:

picPopUp.Visible = False

'MsgBox (ActiveControl.Name)

Select Case PopUpErg%
    Case 0
        cmdDatei(0).Value = True
    Case 1
        cmdDatei(2).Value = True
    Case 2
        cmdDatei(3).Value = True
    Case 3
'        InternerAufrufPara$ = Chr$(0) + "G"
        cmdToolbar(MENU_SF4).Value = True
    Case 4
'        InternerAufrufPara$ = Chr$(0) + "R"
        cmdToolbar(MENU_F7 + 1).Value = True
    Case 5
        Call mnuDruckenInd_Click(0)
    Case 6
        Call mnuDruckenInd_Click(1)
    Case 7
        Call mnuDruckenInd_Click(3)
End Select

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

Private Sub picStammdatenBack_MouseMove(index As Integer, Button As Integer, Shift As Integer, X As Single, y As Single)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("picStammdatenBack_MouseMove")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
Select Case DefErrAnswer(Err.Source, Err.Number, Err.Description, DefErrModul)
Case vbRetry
  Resume
Case vbIgnore
  Resume Next
End Select
End
DefErrEnd:
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!

Call picBack_MouseMove(0, Button, Shift, X, y)

Call DefErrPop
End Sub

Private Sub picStammdatenBackLeer_MouseMove(Button As Integer, Shift As Integer, X As Single, y As Single)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("picStammdatenBackLeer_MouseMove")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
Select Case DefErrAnswer(Err.Source, Err.Number, Err.Description, DefErrModul)
Case vbRetry
  Resume
Case vbIgnore
  Resume Next
End Select
End
DefErrEnd:
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!

Call picBack_MouseMove(0, Button, Shift, X, y)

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

If (picToolTip.Visible = True) Then
    picToolTip.Visible = False
End If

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

Sub PaintTab(index)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("PaintTab")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
Select Case DefErrAnswer(Err.Source, Err.Number, Err.Description, DefErrModul)
Case vbRetry
  Resume
Case vbIgnore
  Resume Next
End Select
End
DefErrEnd:
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Dim i%, TextHe%, iAdd%
Dim RetVal&, lColor&, bColor&(1)
Dim xStart#, X#, y#
Dim h$
Dim c As Control

'Call DefErrPop: Exit Sub
With picTab(index)
    If (index = 0) Then
'        .Left = picStammdatenBack(0).Left + 15
    Else
        .Left = picTab(index - 1).Left + picTab(index - 1).Width '+ 90
    End If
    
    .Top = picTab(0).Top
    .Width = 3000   ' tabOptionen.Width - 3 * wpara.LinksX
    .Height = picTab(0).Height
    .BorderStyle = 0
    
    .Enabled = False
    If (TabEnabled(0) = 0) Then
        bColor(0) = RGB(150, 150, 150)
        bColor(1) = RGB(165, 165, 165)
    ElseIf (index = AktTab) Then
        bColor(0) = picStammdatenBack(0).BackColor
        bColor(1) = RGB(242, 237, 192)  'bColor(0)
        .Enabled = True
    ElseIf (TabEnabled(index + 1)) Then
        bColor(0) = RGB(199, 176, 123)
        bColor(1) = RGB(214, 191, 138)
        .Enabled = True
    Else
        bColor(0) = RGB(150, 150, 150)
        bColor(1) = RGB(165, 165, 165)
    End If
    
    .BackColor = RGB(200, 200, 200)
    
    .FillStyle = vbSolid
    .FillColor = bColor(0)
    .ForeColor = bColor(0)
    RoundRect .hdc, 0, 0, .Width, .Height, 10, 10
    
    .FillColor = bColor(1)
    .ForeColor = .FillColor
    RoundRect .hdc, 2, 2, .Width, 10, 10, 10
    picTab(index).Line (30, 90)-(.Width, .Height / 2), .FillColor, BF
    
    TextHe = .TextHeight("Äg")
    
    .CurrentX = 90
    .CurrentY = (.Height - TextHe) / 2
    
    If (TabEnabled(0) = 0) Then
        .ForeColor = vbWhite
    ElseIf (index = AktTab) Then
        .ForeColor = RGB(135, 61, 52) ' vbWhite
    Else
        .ForeColor = vbWhite
    End If
    .FillStyle = vbSolid
    .FillColor = .ForeColor
    RoundRect .hdc, .CurrentX / Screen.TwipsPerPixelX, (.CurrentY) / Screen.TwipsPerPixelY, (.CurrentX + TextHe) / Screen.TwipsPerPixelX, (.CurrentY + TextHe) / Screen.TwipsPerPixelY, 5, 5
    
    If (TabEnabled(0) = 0) Then
        .ForeColor = .BackColor
    ElseIf (index = AktTab) Then
        .ForeColor = vbWhite
    Else
        .ForeColor = .BackColor
    End If
    h$ = CStr(index + 1)
    .CurrentX = 90 + (TextHe - .TextWidth(h$)) / 2
    picTab(index).Print h$;
    
    If (TabEnabled(0) = 0) Then
        .ForeColor = vbWhite
    ElseIf (index = AktTab) Then
        .ForeColor = RGB(135, 61, 52) ' vbWhite
    Else
        .ForeColor = vbWhite
    End If
    h = TabNamen(index + 1)
    .CurrentX = 60 + TextHe + 150
    picTab(index).Print h$;
    
    .Width = .CurrentX + 1800

    .ForeColor = RGB(200, 200, 200) ' vbWhite
    
    xStart = .CurrentX + 150
    For i = 0 To 180
        y = -Sin((i + 90) * PI / 180) + 1
        y = y * .ScaleHeight / 2
        X = i * 510# / 180
        picTab(index).Line (xStart + X, 0)-(xStart + X, y), .ForeColor
        SetPixel .hdc, (xStart + X) / Screen.TwipsPerPixelX, y / Screen.TwipsPerPixelY + 1, bColor(0)
    Next i
    .Width = xStart + 480   ' 600
    
    .TabStop = False
    .Visible = True
    
    .Refresh
End With

With picStammdatenBack(index)
'    If (Index = 0) Then
    If (index = AktTab) Then
        .Width = tabStammdaten.Width - 30 '- 3 * wpara.LinksX
        .Height = tabStammdaten.Height - (.Top - tabStammdaten.Top) - 210
    Else
        .Width = 900
        .Height = 900
    End If
    
    .TabStop = False
    .Visible = (index = AktTab)
End With

Call DefErrPop: Exit Sub

With picStammdatenBack(index)
    If (index = 0) Then
    ElseIf (index = AktTab) Then
        .Width = tabStammdaten.Width - 30 '- 3 * wpara.LinksX
        .Height = tabStammdaten.Height - (.Top - tabStammdaten.Top) - 210

        .BackColor = RGB(232, 217, 172)
        Call wpara.FillGradient(picStammdatenBack(index), 0, 0, .ScaleWidth / Screen.TwipsPerPixelX, .ScaleHeight / Screen.TwipsPerPixelY, RGB(232, 217, 172), RGB(252, 247, 202))
        picStammdatenBack(index).Line (0, .ScaleHeight - (50 * wpara.BildFaktor) * 15)-(.ScaleWidth, .ScaleHeight), .BackColor, BF
'        .BackColor = picStammdatenBack(0).BackColor
'        BitBlt .hdc, 0, 0, .ScaleWidth / Screen.TwipsPerPixelX, .ScaleHeight / Screen.TwipsPerPixelY, picStammdatenBack(0).hdc, 0, 0, SRCCOPY
    Else
        .Width = 900
        .Height = 900
    End If
    
    .TabStop = False
    .Visible = (index = AktTab)
End With

If (index = AktTab) Then
    On Error Resume Next
    For Each c In Controls
        If (c.tag <> "0") Then
            If (c.Container.Name = picStammdatenBack(0).Name) Then
                If (c.Container.index = index) Then
                    If (TypeOf c Is TextBox) Or (TypeOf c Is ComboBox) Then
        '                If (TypeOf c Is ComboBox) Then
        '                    Call wpara.ControlBorderless(c)
        '                ElseIf (c.Appearance = 1) Then
        '                    Call wpara.ControlBorderless(c, 2, 2)
        '                Else
        '                    Call wpara.ControlBorderless(c, 1, 1)
        '                End If
        
                        If (c.Enabled) And (c.Locked = 0) Then
                            c.BackColor = vbWhite
                        Else
                            c.BackColor = lblStammdaten(0).BackColor
                        End If
                        
                        If (c.Visible) Then
                            With c.Container
                                .ForeColor = RGB(180, 180, 180) ' vbWhite
                                .FillStyle = vbSolid
                                .FillColor = c.BackColor
                
                                RoundRect .hdc, (c.Left - 60) / Screen.TwipsPerPixelX, (c.Top - 30) / Screen.TwipsPerPixelY, (c.Left + c.Width + 60) / Screen.TwipsPerPixelX, (c.Top + c.Height + 15) / Screen.TwipsPerPixelY, 10, 10
                            End With
                        End If
                    ElseIf (TypeOf c Is MSFlexGrid) Then
                        iAdd = 120  'wpara.NlFlexBackY
                        If (c.Enabled) And (c.Locked = 0) Then
                            c.BackColor = vbWhite
                        Else
                            c.BackColor = lblStammdaten(0).BackColor
                        End If
                        
                        If (c.Visible) Then
                            With c.Container
                                .ForeColor = RGB(180, 180, 180) ' vbWhite
                                .FillStyle = vbSolid
                                .FillColor = c.BackColor
                            End With
                            With c
                                RoundRect .Container.hdc, (.Left - iAdd) / Screen.TwipsPerPixelX, (.Top - iAdd) / Screen.TwipsPerPixelY, (.Left + .Width + iAdd) / Screen.TwipsPerPixelX, (.Top + .Height + iAdd) / Screen.TwipsPerPixelY, 20, 20
                            End With
                        End If
                    End If
                End If
            End If
        End If
    Next
    picStammdatenBack(index).Refresh
    On Error GoTo DefErr
End If

'tabOptionen.Visible = False

Call DefErrPop
End Sub

Private Sub picTab_Click(index As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("picTab_Click")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
Select Case DefErrAnswer(Err.Source, Err.Number, Err.Description, DefErrModul)
Case vbRetry
  Resume
Case vbIgnore
  Resume Next
End Select
End
DefErrEnd:
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
'If (tabStammdaten.Visible = False) Then Call DefErrPop: Exit Sub

If (TabEnabled(0)) And (TabEnabled(index + 1)) Then
    Call TabDisable
    Call TabEnable(index)
End If

Call DefErrPop
End Sub

Private Function SpaceY%(Optional AnzPixel% = 5)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("SpaceY%")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
Select Case DefErrAnswer(Err.Source, Err.Number, Err.Description, DefErrModul)
Case vbRetry
  Resume
Case vbIgnore
  Resume Next
End Select
End
DefErrEnd:
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!

SpaceY = (2 * yDiff + 30 + 15 + AnzPixel * Screen.TwipsPerPixelY) * wpara.FaktorY

Call DefErrPop
End Function

Private Sub lblchkStammdaten2_Click(index As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("lblchkStammdaten2_Click")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
Select Case DefErrAnswer(Err.Source, Err.Number, Err.Description, DefErrModul)
Case vbRetry
  Resume
Case vbIgnore
  Resume Next
End Select
End
DefErrEnd:
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!

With chkStammdaten2(index)
    If (.Enabled) Then
        If (.Value) Then
            .Value = 0
        Else
            .Value = 1
        End If
        .SetFocus
    End If
End With

Call DefErrPop
End Sub

Private Sub chkStammdaten2_GotFocus(index As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("chkStammdaten2_GotFocus")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
Select Case DefErrAnswer(Err.Source, Err.Number, Err.Description, DefErrModul)
Case vbRetry
  Resume
Case vbIgnore
  Resume Next
End Select
End
DefErrEnd:
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!

Call nlCheckBox(chkStammdaten2(index).Name, index)

Call DefErrPop
End Sub

Private Sub chkStammdaten2_LostFocus(index As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("chkStammdaten2_LostFocus")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
Select Case DefErrAnswer(Err.Source, Err.Number, Err.Description, DefErrModul)
Case vbRetry
  Resume
Case vbIgnore
  Resume Next
End Select
End
DefErrEnd:
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!

Call nlCheckBox(chkStammdaten2(index).Name, index, 0)

Call DefErrPop
End Sub

Private Sub lblchkStammdaten7_Click(index As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("lblchkStammdaten7_Click")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
Select Case DefErrAnswer(Err.Source, Err.Number, Err.Description, DefErrModul)
Case vbRetry
  Resume
Case vbIgnore
  Resume Next
End Select
End
DefErrEnd:
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!

With chkStammdaten7(index)
    If (.Enabled) Then
        If (.Value) Then
            .Value = 0
        Else
            .Value = 1
        End If
        .SetFocus
    End If
End With

Call DefErrPop
End Sub

Private Sub chkStammdaten7_GotFocus(index As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("chkStammdaten7_GotFocus")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
Select Case DefErrAnswer(Err.Source, Err.Number, Err.Description, DefErrModul)
Case vbRetry
  Resume
Case vbIgnore
  Resume Next
End Select
End
DefErrEnd:
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!

Call nlCheckBox(chkStammdaten7(index).Name, index)

Call DefErrPop
End Sub

Private Sub chkStammdaten7_LostFocus(index As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("chkStammdaten7_LostFocus")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
Select Case DefErrAnswer(Err.Source, Err.Number, Err.Description, DefErrModul)
Case vbRetry
  Resume
Case vbIgnore
  Resume Next
End Select
End
DefErrEnd:
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!

Call nlCheckBox(chkStammdaten7(index).Name, index, 0)

Call DefErrPop
End Sub

Sub nlCheckBox(sCheckBox$, index As Integer, Optional GotFocus% = True)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("nlCheckBox")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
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
Dim Such$
Dim c As Object

Such = "lbl" + sCheckBox

On Error Resume Next
For Each c In Controls
    If (c.Name = Such) Then
        ok = True
        If (index >= 0) Then
            ok = (c.index = index)
        End If
        If (ok) Then
            If (GotFocus) Then
'                c.Font.underline = True
'                c.ForeColor = vbHighlight
                c.BackStyle = 1
                c.BackColor = vbHighlight
                c.ForeColor = vbWhite
            Else
'                c.Font.underline = 0
'                c.ForeColor = vbBlack
                c.BackStyle = 0
                c.BackColor = vbHighlight
                c.ForeColor = vbBlack
            End If
        End If
    End If
Next
On Error GoTo DefErr

Call DefErrPop
End Sub


Private Sub picStammdatenBack_Paint(index As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("picStammdatenBack_Paint")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
Select Case DefErrAnswer(Err.Source, Err.Number, Err.Description, DefErrModul)
Case vbRetry
  Resume
Case vbIgnore
  Resume Next
End Select
End
DefErrEnd:
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Dim c As Control
    
With picStammdatenBack(index)
    .BackColor = RGB(232, 217, 172)
    Call wpara.FillGradient(picStammdatenBack(index), 0, 0, .ScaleWidth / Screen.TwipsPerPixelX, .ScaleHeight / Screen.TwipsPerPixelY, RGB(232, 217, 172), RGB(252, 247, 202))
    picStammdatenBack(index).Line (0, .ScaleHeight - (50 * wpara.BildFaktor) * 15)-(.ScaleWidth, .ScaleHeight), .BackColor, BF
End With

On Error Resume Next
For Each c In Controls
    If (c.tag <> "0") Then
        If (c.Container.Name = picStammdatenBack(0).Name) Then
            If (c.Container.index = index) Then
                If (TypeOf c Is TextBox) Or (TypeOf c Is ComboBox) Then
    '                If (TypeOf c Is ComboBox) Then
    '                    Call wpara.ControlBorderless(c)
    '                ElseIf (c.Appearance = 1) Then
    '                    Call wpara.ControlBorderless(c, 2, 2)
    '                Else
    '                    Call wpara.ControlBorderless(c, 1, 1)
    '                End If
    
                    If (c.Enabled) And (c.Locked = 0) Then
                        c.BackColor = vbWhite
                    Else
                        c.BackColor = lblStammdaten(0).BackColor
                    End If
                    
                    If (c.Visible) Then
                        With c.Container
                            .ForeColor = RGB(180, 180, 180) ' vbWhite
                            .FillStyle = vbSolid
                            .FillColor = c.BackColor
            
                            RoundRect .hdc, (c.Left - 60) / Screen.TwipsPerPixelX, (c.Top - 30) / Screen.TwipsPerPixelY, (c.Left + c.Width + 60) / Screen.TwipsPerPixelX, (c.Top + c.Height + 15) / Screen.TwipsPerPixelY, 10, 10
                        End With
                    End If
                ElseIf (TypeOf c Is CheckBox) Or (TypeOf c Is OptionButton) Then
                    With c
                        .BackColor = GetPixel(.Container.hdc, .Left / Screen.TwipsPerPixelX - 2, .Top / Screen.TwipsPerPixelY)
                        .Height = 0
                        .Width = .Height * 3 / 4 '- 30
                    End With
                End If
            End If
        End If
    End If
Next
'picStammdatenBack(Index).Refresh
On Error GoTo DefErr

Call DefErrPop
End Sub

Private Sub picStammdatenBackLeer_Paint()
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("picStammdatenBackLeer_Paint")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
Select Case DefErrAnswer(Err.Source, Err.Number, Err.Description, DefErrModul)
Case vbRetry
  Resume
Case vbIgnore
  Resume Next
End Select
End
DefErrEnd:
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!

With picStammdatenBackLeer
    Call wpara.FillGradient(picStammdatenBackLeer, 0, 0, .ScaleWidth / Screen.TwipsPerPixelX, .ScaleHeight / Screen.TwipsPerPixelY, RGB(150, 150, 150), RGB(232, 217, 172))
End With

Call DefErrPop
End Sub

Private Sub mnuMdb2Sql_Click(index As Integer)
'DefErr!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!!
Call DefErrFnc("mnuMdb2Sql_Click")
Call DefErrMod(DefErrModul)
On Error GoTo DefErr
GoTo DefErrEnd
DefErr:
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

Do
    h$ = Trim(MyInputBox("Bitte geben Sie das Passwort für die Konvertierung ein:", "SQL-Konvertierung", Space(21), 999))
    If (h = "") Then
        Exit Do
    ElseIf (UCase(h) = UCase(App.EXEName)) Then
        Exit Do
    End If
Loop

If (h <> "") Then
    If (index = 0) Then
        Call Mdb2Sql("Lagerbewegungen")
    Else
        Call Mdb2Sql("Absagen")
    End If
    Unload Me
End If

Call DefErrPop
End Sub





