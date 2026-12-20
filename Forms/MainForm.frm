VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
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


Private Sub bnReset_Click()
    ucStopWatch1.ResetTimer
End Sub

Private Sub bnStart_Click()
    ucStopWatch1.StartTimer
End Sub

Private Sub bnStop_Click()
    ucStopWatch1.StopTimer
End Sub

Private Sub cbIsNote_Click()
    IsNote = CBool(cbIsNote.Value)
End Sub

Private Sub cmdCheckResult_Click()
    If ucParentBox1.IsCompleted Then
        tbResult.Text = "Completed!!"
    Else
        tbResult.Text = "It's a fail"
    End If
End Sub

Private Sub cmdCreatePuzzle_Click()
    CreateSudoku
    ucParentBox1.SetGame CInt(GameDifficulty), DifficultyIndex
    ucStopWatch1.StartTimer
End Sub

Private Sub Form_Load()
    ucStopWatch1.ResetTimer
    GameDifficulty = Medium
    DifficultyIndex = 2
End Sub

Private Sub LogIn_Click()
    Dim frm As New frmLogin
    frm.Reset
    frmLogin.Show vbModal
    Set frmLogin = Nothing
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
    modMain.LoggedInUser = Nothing
    StatusBar1.Panels(1).Text = "Logged Off"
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
    If ucParentBox1.IsCompleted Then
        MsgBox "You did it!!!", vbExclamation, "Completed"
    End If
End Sub

