VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.1#0"; "mscomctl.OCX"
Begin VB.Form MainForm 
   Caption         =   "Sudoku"
   ClientHeight    =   8715
   ClientLeft      =   60
   ClientTop       =   735
   ClientWidth     =   10770
   LinkTopic       =   "Form1"
   ScaleHeight     =   8715
   ScaleWidth      =   10770
   StartUpPosition =   2  'CenterScreen
   Begin MSComctlLib.StatusBar StatusBar1 
      Align           =   2  'Align Bottom
      Height          =   375
      Left            =   0
      TabIndex        =   16
      Top             =   8340
      Width           =   10770
      _ExtentX        =   18997
      _ExtentY        =   661
      _Version        =   393216
      BeginProperty Panels {8E3867A5-8586-11D1-B16A-00C0F0283628} 
         NumPanels       =   1
         BeginProperty Panel1 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            AutoSize        =   1
            Bevel           =   0
            Object.Width           =   18468
            MinWidth        =   5292
         EndProperty
      EndProperty
   End
   Begin VB.Frame Frame1 
      Caption         =   "Game"
      Height          =   1335
      Left            =   6480
      TabIndex        =   2
      Top             =   1560
      Width           =   4050
      Begin VB.CommandButton cmdCreatePuzzle 
         Caption         =   "Create"
         Height          =   330
         Left            =   2160
         TabIndex        =   8
         Top             =   720
         Width           =   1110
      End
      Begin VB.OptionButton Option1 
         Caption         =   "Expert"
         Height          =   240
         Index           =   4
         Left            =   1320
         TabIndex        =   7
         Top             =   720
         Width           =   1335
      End
      Begin VB.OptionButton Option1 
         Caption         =   "Hard"
         Height          =   240
         Index           =   3
         Left            =   120
         TabIndex        =   6
         Top             =   720
         Width           =   1335
      End
      Begin VB.OptionButton Option1 
         Caption         =   "Medium"
         Height          =   240
         Index           =   2
         Left            =   2040
         TabIndex        =   5
         Top             =   360
         Value           =   -1  'True
         Width           =   1335
      End
      Begin VB.OptionButton Option1 
         Caption         =   "Easy"
         Height          =   240
         Index           =   1
         Left            =   1320
         TabIndex        =   4
         Top             =   360
         Width           =   1215
      End
      Begin VB.OptionButton Option1 
         Caption         =   "Very Easy"
         Height          =   240
         Index           =   0
         Left            =   150
         TabIndex        =   3
         Top             =   345
         Width           =   1335
      End
   End
   Begin VB.TextBox tbResult 
      Height          =   300
      Left            =   6600
      TabIndex        =   15
      Top             =   4320
      Width           =   2970
   End
   Begin VB.CheckBox cbPlayOffline 
      Caption         =   "Play Offline"
      Enabled         =   0   'False
      Height          =   375
      Left            =   6600
      TabIndex        =   17
      Top             =   4800
      Visible         =   0   'False
      Width           =   1935
   End
   Begin VB.CommandButton cmdCheckResult 
      Caption         =   "Check Result"
      Height          =   330
      Left            =   6600
      TabIndex        =   14
      Top             =   3840
      Width           =   1650
   End
   Begin VB.CommandButton bnReset 
      Caption         =   "Reset"
      Height          =   570
      Left            =   8760
      TabIndex        =   13
      Top             =   3000
      Width           =   975
   End
   Begin VB.CommandButton bnStop 
      Caption         =   "Stop"
      Height          =   570
      Left            =   6600
      TabIndex        =   11
      Top             =   3000
      Width           =   975
   End
   Begin Sudoku.ucStopWatch ucStopWatch1 
      Height          =   615
      Left            =   4440
      TabIndex        =   1
      Top             =   840
      Width           =   2055
      _ExtentX        =   7435
      _ExtentY        =   1296
   End
   Begin VB.CommandButton bnStart 
      Caption         =   "Start"
      Height          =   570
      Left            =   7680
      TabIndex        =   10
      Top             =   3000
      Width           =   975
   End
   Begin Sudoku.ucParentBox ucParentBox1 
      Height          =   6615
      Left            =   240
      TabIndex        =   9
      Top             =   1560
      Width           =   6315
      _ExtentX        =   11139
      _ExtentY        =   11668
   End
   Begin VB.CheckBox cbIsNote 
      Caption         =   "Is Note"
      BeginProperty Font 
         Name            =   "Segoe UI"
         Size            =   15.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   405
      Left            =   240
      TabIndex        =   12
      Top             =   1080
      Width           =   1620
   End
   Begin VB.Label lblRecordingStatus 
      Caption         =   "No active game"
      Height          =   375
      Left            =   6600
      TabIndex        =   18
      Top             =   5280
      Width           =   3255
   End
   Begin VB.Label Label1 
      Caption         =   "Jules Suduko Game"
      BeginProperty Font 
         Name            =   "Comic Sans MS"
         Size            =   20.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   600
      Left            =   120
      TabIndex        =   0
      Top             =   0
      Width           =   6315
   End
   Begin VB.Menu User 
      Caption         =   "User"
      Begin VB.Menu LogIn 
         Caption         =   "Log In"
      End
      Begin VB.Menu LogOut 
         Caption         =   "Log Out"
         Shortcut        =   ^U
      End
   End
End
Attribute VB_Name = "MainForm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim StartDate As Date
Dim Solution() As Integer
Dim GameDifficulty As Difficulty
Dim LoggedInUser As User
Dim DifficultyIndex As Integer
Private GameRunning As Boolean
Private GameSessionStarted As Boolean
Private GameOffline As Boolean
Private GameRecording As Boolean
Private GameCompleted As Boolean


Private Sub bnReset_Click()
    ucStopWatch1.StopTimer
    SaveGameState "Reset"
    ucParentBox1.EndGame
    ucStopWatch1.ResetTimer
    GameRunning = False
    ucParentBox1.Enabled = False
    GameSessionStarted = False
    GameOffline = False
    GameRecording = False
    GameCompleted = False
    UpdateGameControls
End Sub

Private Sub bnStart_Click()
    If GameRunning Then Exit Sub
    If Not ucParentBox1.PuzzleReady Then
        MsgBox "Create a puzzle before starting a game.", vbInformation, "Sudoku"
        Exit Sub
    End If
    If Not GameSessionStarted Then
        If GameCompleted Then
            ucStopWatch1.ResetTimer
            tbResult.Text = ""
            GameCompleted = False
        End If
        GameRecording = IsUserLoggedIn() And cbPlayOffline.value = vbUnchecked
        GameSessionStarted = True
        UpdateGameControls
    End If
    StartGameLogging
    ucStopWatch1.StartTimer
    GameRunning = True
    ucParentBox1.Enabled = True
    UpdateGameControls
End Sub

Private Sub bnStop_Click()
    If Not GameRunning Then Exit Sub
    ucStopWatch1.StopTimer
    GameRunning = False
    ucParentBox1.Enabled = False
    UpdateGameControls
    SaveGameState "Stopped"
End Sub

Private Sub cbIsNote_Click()
    IsNote = CBool(cbIsNote.value)
End Sub

Private Sub cmdCheckResult_Click()
    If ucParentBox1.IsCompleted Then
        tbResult.Text = "Completed!!"
    Else
        tbResult.Text = "It's a fail"
    End If
End Sub

Private Sub cmdCreatePuzzle_Click()
    ucStopWatch1.StopTimer
    SaveGameState "Replaced"
    ucParentBox1.EndGame
    ucStopWatch1.ResetTimer
    GameRunning = False
    ucParentBox1.Enabled = False
    GameSessionStarted = False
    GameOffline = False
    GameRecording = False
    GameCompleted = False
    UpdateGameControls
    CreateSudoku
    ucParentBox1.SetGame CInt(GameDifficulty), DifficultyIndex
    bnStart_Click
End Sub

Private Sub Form_Load()
    ucStopWatch1.ResetTimer
    ucParentBox1.Enabled = False
    GameDifficulty = Medium
    DifficultyIndex = 2
    UpdateGameControls
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    If GameRunning Then
        ucStopWatch1.StopTimer
        SaveGameState "Stopped"
    End If
End Sub

Private Sub StartGameLogging()
    If Not GameRecording Or GameOffline Or Not IsUserLoggedIn() Then Exit Sub
    On Error GoTo DatabaseError
    ucParentBox1.StartGame
    Exit Sub
DatabaseError:
    HandleDatabaseError Err.Description
End Sub

Private Sub SaveGameState(ByVal GameStatus As String)
    If Not GameRecording Or GameOffline Or Not IsUserLoggedIn() Then Exit Sub
    On Error GoTo DatabaseError
    ucParentBox1.SaveState GameStatus, ucStopWatch1.ElapsedSeconds
    Exit Sub
DatabaseError:
    HandleDatabaseError Err.Description
End Sub

Public Sub HandleDatabaseError(ByVal Description As String)
    If GameOffline Then Exit Sub
    If Not GameSessionStarted Then
        MsgBox "Database error: " & Description, vbExclamation, "Database error"
        Exit Sub
    End If
    GameOffline = True
    UpdateGameControls
    MsgBox "Database error: " & Description & vbCrLf & vbCrLf & _
        "This game will continue without database logging. Unsaved changes cannot be recovered. " & _
        "Logging can be used again for the next game.", vbExclamation, "Database error"
End Sub

Private Sub ucParentBox1_MoveMade(ByVal CellIndex As Integer, ByVal OldValue As Integer, ByVal NewValue As Integer, Cancel As Boolean)
    If Not GameRecording Or GameOffline Or Not IsUserLoggedIn() Then Exit Sub
    On Error GoTo DatabaseError
    ucParentBox1.SaveMove CellIndex, OldValue, NewValue
    Exit Sub
DatabaseError:
    HandleDatabaseError Err.Description
End Sub

Private Sub LogIn_Click()
    Dim frm As New frmLogin
    frm.Reset
    frmLogin.Show vbModal
    Set frmLogin = Nothing
    UpdateGameControls
    If modMain.LoggedInUser Is Nothing Then
        StatusBar1.Panels(1).Text = "Logged Off"
        Exit Sub
    End If
    
    If modMain.LoggedInUser.IsValidUser Then
        StatusBar1.Panels(1).Text = "Logged in as " + modMain.LoggedInUser.FirstName + " " + modMain.LoggedInUser.Surname
    Else
        StatusBar1.Panels(1).Text = "Logged Off"
    End If
End Sub

Private Sub LogOut_Click()
    SaveGameState "LoggedOut"
    GameRecording = False
    modMain.LoggedInUser = Nothing
    StatusBar1.Panels(1).Text = "Logged Off"
    UpdateGameControls
End Sub

Private Function IsUserLoggedIn() As Boolean
    If Not modMain.LoggedInUser Is Nothing Then
        IsUserLoggedIn = modMain.LoggedInUser.IsValidUser
    End If
End Function

Private Sub UpdateGameControls()
    Dim LoggedIn As Boolean
    LoggedIn = IsUserLoggedIn()
    cbPlayOffline.Visible = LoggedIn
    cbPlayOffline.Enabled = LoggedIn And Not GameSessionStarted
    LogIn.Enabled = Not GameOffline And (Not GameSessionStarted Or Not LoggedIn)
    If Not GameSessionStarted Then
        lblRecordingStatus.Caption = "No active game"
    ElseIf GameOffline Then
        lblRecordingStatus.Caption = "Database unavailable"
    ElseIf GameRecording Then
        If GameRunning Then
            lblRecordingStatus.Caption = "Recording"
        Else
            lblRecordingStatus.Caption = "Recording (paused)"
        End If
    Else
        lblRecordingStatus.Caption = "Offline"
    End If
End Sub

Private Sub Option1_Click(Index As Integer)
    DifficultyIndex = Index
    Select Case Index
        Case 0
            GameDifficulty = VeryEasy
        Case 1
            GameDifficulty = Easy
        Case 2
            GameDifficulty = Medium
        Case 3
            GameDifficulty = Hard
        Case 4
            GameDifficulty = Expert
    End Select
End Sub


Private Sub ucParentBox1_CheckWin()
    If GameRunning And ucParentBox1.IsCompleted Then
        ucStopWatch1.StopTimer
        GameRunning = False
        ucParentBox1.Enabled = False
        SaveGameState "Completed"
        ucParentBox1.EndGame
        GameSessionStarted = False
        GameOffline = False
        GameRecording = False
        GameCompleted = True
        UpdateGameControls
        tbResult.Text = "Completed!!"
        MsgBox "You did it!!!", vbExclamation, "Completed"
    End If
End Sub

