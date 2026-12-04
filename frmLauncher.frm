VERSION 5.00
Begin VB.Form frmLauncher 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "RickVB6"
   ClientHeight    =   3000
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   7200
   Icon            =   "frmLauncher.frx":0000
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   200
   ScaleMode       =   3  'Pixel
   ScaleWidth      =   480
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CheckBox chkFullscreen 
      Alignment       =   1  'Right Justify
      Caption         =   "Start fullscreen"
      Height          =   300
      Left            =   2520
      TabIndex        =   5
      Top             =   2445
      Width           =   1560
   End
   Begin VB.CommandButton cmdQuit 
      Cancel          =   -1  'True
      Caption         =   "Close"
      Height          =   375
      Left            =   4320
      TabIndex        =   7
      Top             =   2400
      Width           =   1200
   End
   Begin VB.CommandButton cmdStart 
      Caption         =   "Play"
      Default         =   -1  'True
      Height          =   375
      Left            =   5640
      TabIndex        =   6
      Top             =   2400
      Width           =   1200
   End
   Begin VB.CommandButton cmdEditor 
      Caption         =   "Edit Levels"
      Height          =   375
      Left            =   360
      TabIndex        =   8
      Top             =   2400
      Width           =   1200
   End
   Begin VB.Frame fraArt 
      Caption         =   "Artwork / behaviour"
      Height          =   1200
      Left            =   3840
      TabIndex        =   3
      Top             =   840
      Width           =   3000
      Begin VB.OptionButton optArtPC 
         Caption         =   "IBM PC (CGA, 4 colours)"
         Height          =   300
         Left            =   240
         TabIndex        =   1
         Top             =   720
         Width           =   2640
      End
      Begin VB.OptionButton optArtST 
         Caption         =   "Atari ST (16 colours)"
         Height          =   300
         Left            =   240
         TabIndex        =   0
         Top             =   360
         Width           =   2640
      End
   End
   Begin VB.Frame fraGame 
      Caption         =   "Game"
      Height          =   1200
      Left            =   360
      TabIndex        =   2
      Top             =   840
      Width           =   3240
      Begin VB.OptionButton optGame2 
         Caption         =   "Rick Dangerous II"
         Height          =   300
         Left            =   240
         TabIndex        =   9
         Top             =   720
         Width           =   2880
      End
      Begin VB.OptionButton optGame1 
         Caption         =   "Rick Dangerous"
         Height          =   300
         Left            =   240
         TabIndex        =   10
         Top             =   360
         Width           =   2880
      End
   End
   Begin VB.Image Image1 
      Height          =   480
      Left            =   360
      Picture         =   "frmLauncher.frx":000C
      Top             =   120
      Width           =   480
   End
   Begin VB.Label lblSub 
      Caption         =   "Rick Dangerous I && II - Visual Basic 6 port"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Left            =   1080
      TabIndex        =   4
      Top             =   240
      Width           =   4080
   End
End
Attribute VB_Name = "frmLauncher"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

'
' O    O    O
'  \__/ \__/
'  /=||=||=\   oouuuunnnnnnnnmmmmmmmmmmmmmm\
' // ||_||                 RickVB6          \
' \\ /\ #\     oouuuunnnnnnnnmmmmmmmmmmmmmmmm\
' /=(  \  )==>       by EBArtSoft@ + AI       \
'//  \O_\/         Copyright © 2006 - 2026     \
'\\  || ||        https://www.ebartsoft.com     \
' \==||=||==/  oouuuunnnnnnnnmmmmmmmmmmmmmmmmmmmm\
' ===========
'==== E.B ====
'
'=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!
'
'                            AI ASSISTANCE
'
'                  OpenCode - DeepSeek V4.1 Flash 1017
'
'=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!=!
'
' MIT License
'
' Permission is hereby granted, free of charge, to any person obtaining a copy
' of this software and associated documentation files (the "Software"), to deal
' in the Software without restriction, including without limitation the rights
' to use, copy, modify, merge, publish, distribute, sublicense, and/or sell
' copies of the Software, and to permit persons to whom the Software is
' furnished to do so, subject to the following conditions:
'
' The above copyright notice and this permission notice shall be included in
' all copies or substantial portions of the Software.
'
' THE SOFTWARE IS PROVIDED "AS IS", WITHOUT WARRANTY OF ANY KIND, EXPRESS OR
' IMPLIED, INCLUDING BUT NOT LIMITED TO THE WARRANTIES OF MERCHANTABILITY,
' FITNESS FOR A PARTICULAR PURPOSE AND NONINFRINGEMENT. IN NO EVENT SHALL THE
' AUTHORS OR COPYRIGHT HOLDERS BE LIABLE FOR ANY CLAIM, DAMAGES OR OTHER
' LIABILITY, WHETHER IN AN ACTION OF CONTRACT, TORT OR OTHERWISE, ARISING FROM,
' OUT OF OR IN CONNECTION WITH THE SOFTWARE OR THE USE OR OTHER DEALINGS IN
' THE SOFTWARE.
'

Private Sub Form_Load()
    optGame1.value = (gGame = 1)
    optGame2.value = (gGame = 2)
    optArtST.value = (gArt = RK_ART_ST)
    optArtPC.value = (gArt = RK_ART_PC)
    chkFullscreen.value = Abs(gFullscreen)
    Call LauncherSyncArt
End Sub

Private Sub LauncherSyncArt()
    If optGame2.value Then
        optArtPC.Enabled = False
        optArtST.value = True
    Else
        optArtPC.Enabled = True
    End If
End Sub

Private Sub optGame1_Click()
    Call LauncherSyncArt
End Sub

Private Sub optGame2_Click()
    Call LauncherSyncArt
End Sub

Private Sub cmdStart_Click()
    If optGame2.value Then
        gGame = 2
        gArt = RK_ART_ST
    Else
        gGame = 1
        If optArtPC.value Then gArt = RK_ART_PC Else gArt = RK_ART_ST
    End If
    If gArt = RK_ART_PC Then gBehaviour = RK_BEHAVIOUR_PC Else gBehaviour = RK_BEHAVIOUR_ST
    gFullscreen = (chkFullscreen.value = 1)

    ' The selection must define a complete fresh run; startup data/audio init
    ' now happens after this form closes.
    gPauseStart = False
    gFramesToRun = 0
    gFastMode = False
    gDemo = False
    gRd2SelfTest = False
    gRd2Step = 0
    gRD1MapIndex = 0
    If gGame = RK_GAME_RD2 Then
        gMode = RK_MODE_RD2PLAY
        gFlowMode = False
        gPlayExplicit = False
    Else
        gMode = RK_MODE_RD1PLAY
        gFlowMode = True
        gPlayExplicit = False
    End If

    Call RKConfigSave
    gLauncherDone = True
    Unload Me
End Sub

Private Sub cmdEditor_Click()
    gGame = RK_GAME_RD1
    gArt = RK_ART_ST
    gBehaviour = RK_BEHAVIOUR_ST
    gFullscreen = (chkFullscreen.value = 1)
    gEditorMode = True
    gEditorPath = RKAppDir() & "data\rd1\custom\custom.rcl"
    gMode = RK_MODE_EDITOR
    gSoundEnabled = False
    gShowLauncher = False
    gLauncherDone = True
    Unload Me
End Sub

Private Sub cmdQuit_Click()
    gQuit = True
    Unload Me
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    If Not gLauncherDone Then gQuit = True
End Sub
