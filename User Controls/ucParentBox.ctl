VERSION 5.00
Begin VB.UserControl ucParentBox 
   ClientHeight    =   6600
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   6195
   ScaleHeight     =   6600
   ScaleWidth      =   6195
   Begin Sudoku.ucChildBox ucChildBox1 
      Height          =   2175
      Index           =   0
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   2040
      _ExtentX        =   3598
      _ExtentY        =   3836
   End
   Begin Sudoku.ucChildBox ucChildBox1 
      Height          =   2175
      Index           =   1
      Left            =   2070
      TabIndex        =   1
      Top             =   0
      Width           =   2040
      _ExtentX        =   3598
      _ExtentY        =   3836
   End
   Begin Sudoku.ucChildBox ucChildBox1 
      Height          =   2175
      Index           =   2
      Left            =   4140
      TabIndex        =   2
      Top             =   0
      Width           =   2040
      _ExtentX        =   3598
      _ExtentY        =   3836
   End
   Begin Sudoku.ucChildBox ucChildBox1 
      Height          =   2175
      Index           =   3
      Left            =   0
      TabIndex        =   3
      Top             =   2210
      Width           =   2040
      _ExtentX        =   3598
      _ExtentY        =   3836
   End
   Begin Sudoku.ucChildBox ucChildBox1 
      Height          =   2175
      Index           =   4
      Left            =   2070
      TabIndex        =   4
      Top             =   2210
      Width           =   2040
      _ExtentX        =   3598
      _ExtentY        =   3836
   End
   Begin Sudoku.ucChildBox ucChildBox1 
      Height          =   2175
      Index           =   5
      Left            =   4140
      TabIndex        =   5
      Top             =   2210
      Width           =   2040
      _ExtentX        =   3598
      _ExtentY        =   3836
   End
   Begin Sudoku.ucChildBox ucChildBox1 
      Height          =   2175
      Index           =   6
      Left            =   0
      TabIndex        =   6
      Top             =   4410
      Width           =   2040
      _ExtentX        =   3598
      _ExtentY        =   3836
   End
   Begin Sudoku.ucChildBox ucChildBox1 
      Height          =   2175
      Index           =   7
      Left            =   2070
      TabIndex        =   7
      Top             =   4410
      Width           =   2040
      _ExtentX        =   3598
      _ExtentY        =   3836
   End
   Begin Sudoku.ucChildBox ucChildBox1 
      Height          =   2175
      Index           =   8
      Left            =   4140
      TabIndex        =   8
      Top             =   4410
      Width           =   2040
      _ExtentX        =   3598
      _ExtentY        =   3836
   End
   Begin VB.Line Line4 
      BorderWidth     =   3
      X1              =   0
      X2              =   6160
      Y1              =   4390
      Y2              =   4390
   End
   Begin VB.Line Line3 
      BorderWidth     =   3
      X1              =   0
      X2              =   6160
      Y1              =   2190
      Y2              =   2190
   End
   Begin VB.Line Line2 
      BorderWidth     =   3
      X1              =   4120
      X2              =   4120
      Y1              =   0
      Y2              =   6560
   End
   Begin VB.Line Line1 
      BorderWidth     =   3
      X1              =   2040
      X2              =   2040
      Y1              =   0
      Y2              =   6560
   End
End
Attribute VB_Name = "ucParentBox"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Public Event CheckWin()
Public Event MoveMade(ByVal CellIndex As Integer, ByVal OldValue As Integer, ByVal NewValue As Integer, Cancel As Boolean)
Private CurrentGameID As Long
Private GameSolution As String
Private GameLocks As String
Private GameDifficulty As Integer
Private HasGame As Boolean
Private IsEnabled As Boolean

Private Sub ucChildBox1_MoveMade(Index As Integer, ByVal BoxIndex As Integer, ByVal OldValue As Integer, ByVal NewValue As Integer, Cancel As Boolean)
    Dim CellIndex As Integer
    CellIndex = ((Index \ 3) * 3 + BoxIndex \ 3) * 9 + (Index Mod 3) * 3 + BoxIndex Mod 3
    RaiseEvent MoveMade(CellIndex, OldValue, NewValue, Cancel)
End Sub

Private Sub ucChildBox1_CheckWin(Index As Integer)
    RaiseEvent CheckWin
End Sub

Private Sub ucChildBox1_FocusBox(Index As Integer, ChildIndex As Integer, BoxIndex As Integer)
    ucChildBox1(ChildIndex).SetFocusOnBox (BoxIndex)
End Sub

Private Sub ucChildBox1_GotFocus(Index As Integer)
    ucChildBox1.Item(Index).MyIndex = Index
End Sub

Private Function CurrentInput() As String
    Dim row As Integer, col As Integer, box As Integer, cell As Integer
    Dim value As String
    For row = 0 To 8
        For col = 0 To 8
            box = (row \ 3) * 3 + col \ 3
            cell = (row Mod 3) * 3 + col Mod 3
            value = ucChildBox1(box).InputAt(cell)
            If Len(value) = 0 Then value = "0"
            CurrentInput = CurrentInput & value
        Next col
    Next row
End Function

Public Property Get PuzzleReady() As Boolean
    PuzzleReady = HasGame
End Property

Public Property Get Enabled() As Boolean
    Enabled = IsEnabled
End Property

Public Property Let Enabled(ByVal value As Boolean)
    Dim i As Integer
    IsEnabled = value
    For i = 0 To 8
        ucChildBox1(i).Enabled = value
    Next
End Property

Public Sub StartGame()
    If Not CanSave Then Err.Raise vbObjectError + 2, "StartGame", "A logged-in user is required to record a game."
    If CurrentGameID <> 0 Then
        With modMain.DbInstance
            .AddParameter "a", adInteger, adParamInput, CurrentGameID
            .ExecuteNonQuery "UPDATE Games SET GameStatus='Running', EndedAt=NULL WHERE GameID=?", adCmdText
        End With
        Exit Sub
    End If
    With modMain.DbInstance
        .AddParameter "a", adInteger, adParamInput, modMain.LoggedInUser.UserID
        .AddParameterWithSize "b", adVarChar, adParamInput, GameSolution, 200
        .AddParameter "c", adInteger, adParamInput, GameDifficulty
        .AddParameterWithSize "d", adVarChar, adParamInput, CurrentInput(), 81
        .AddParameterWithSize "e", adVarChar, adParamInput, GameLocks, 300
        CurrentGameID = CLng(.GetFirstRecord("SET NOCOUNT ON; SET XACT_ABORT ON; BEGIN TRANSACTION; " & _
            "INSERT INTO Games(UserID,Game,Difficulty,InitialInput,StartedAt,GameStatus,ElapsedSeconds) VALUES (?,?,?,?,GETDATE(),'Running',0); " & _
            "DECLARE @id int = SCOPE_IDENTITY(); INSERT INTO GameLocks(GameID,Locks) VALUES (@id,?); " & _
            "COMMIT TRANSACTION; SELECT @id;", adCmdText))
    End With
End Sub

Public Sub SaveState(ByVal Status As String, ByVal ElapsedSeconds As Long)
    If CurrentGameID = 0 Then Exit Sub
    If Not CanSave Then Err.Raise vbObjectError + 2, "SaveState", "A logged-in user is required to record a game."
    With modMain.DbInstance
        .AddParameterWithSize "a", adVarChar, adParamInput, Status, 20
        .AddParameter "b", adInteger, adParamInput, ElapsedSeconds
        .AddParameter "c", adInteger, adParamInput, CurrentGameID
        .ExecuteNonQuery "UPDATE Games SET GameStatus=?, ElapsedSeconds=?, EndedAt=GETDATE() WHERE GameID=?", adCmdText
    End With
End Sub

Public Sub EndGame()
    CurrentGameID = 0
End Sub

Public Sub SaveMove(ByVal CellIndex As Integer, ByVal OldValue As Integer, ByVal NewValue As Integer)
    If CurrentGameID = 0 Then Err.Raise vbObjectError + 1, "SaveMove", "Start the game before making a move."
    If Not CanSave Then Err.Raise vbObjectError + 2, "SaveMove", "A logged-in user is required to record a game."
    With modMain.DbInstance
        .AddParameter "a", adInteger, adParamInput, CurrentGameID
        .AddParameter "b", adInteger, adParamInput, CellIndex
        .AddParameter "c", adInteger, adParamInput, OldValue
        .AddParameter "d", adInteger, adParamInput, NewValue
        .ExecuteNonQuery "INSERT INTO GameMoves(GameID,CellIndex,OldValue,NewValue) VALUES (?,?,?,?)", adCmdText
    End With
End Sub

Public Sub SetGame(pLockedNumbers As Integer, DifficultyIndex As Integer)
    'loop through the box controls and add the game
    Dim i As Integer
    
    GameSolution = Join(arrSudoku, ",")
    GameDifficulty = DifficultyIndex
    HasGame = False
       
    ucChildBox1(0).AddNumber 0, arrSudoku(0)
    ucChildBox1(0).AddNumber 1, arrSudoku(1)
    ucChildBox1(0).AddNumber 2, arrSudoku(2)
    ucChildBox1(1).AddNumber 0, arrSudoku(3)
    ucChildBox1(1).AddNumber 1, arrSudoku(4)
    ucChildBox1(1).AddNumber 2, arrSudoku(5)
    ucChildBox1(2).AddNumber 0, arrSudoku(6)
    ucChildBox1(2).AddNumber 1, arrSudoku(7)
    ucChildBox1(2).AddNumber 2, arrSudoku(8)
    ucChildBox1(0).AddNumber 3, arrSudoku(9)
    ucChildBox1(0).AddNumber 4, arrSudoku(10)
    ucChildBox1(0).AddNumber 5, arrSudoku(11)
    ucChildBox1(1).AddNumber 3, arrSudoku(12)
    ucChildBox1(1).AddNumber 4, arrSudoku(13)
    ucChildBox1(1).AddNumber 5, arrSudoku(14)
    ucChildBox1(2).AddNumber 3, arrSudoku(15)
    ucChildBox1(2).AddNumber 4, arrSudoku(16)
    ucChildBox1(2).AddNumber 5, arrSudoku(17)
    ucChildBox1(0).AddNumber 6, arrSudoku(18)
    ucChildBox1(0).AddNumber 7, arrSudoku(19)
    ucChildBox1(0).AddNumber 8, arrSudoku(20)
    ucChildBox1(1).AddNumber 6, arrSudoku(21)
    ucChildBox1(1).AddNumber 7, arrSudoku(22)
    ucChildBox1(1).AddNumber 8, arrSudoku(23)
    ucChildBox1(2).AddNumber 6, arrSudoku(24)
    ucChildBox1(2).AddNumber 7, arrSudoku(25)
    ucChildBox1(2).AddNumber 8, arrSudoku(26)
    ucChildBox1(3).AddNumber 0, arrSudoku(27)
    ucChildBox1(3).AddNumber 1, arrSudoku(28)
    ucChildBox1(3).AddNumber 2, arrSudoku(29)
    ucChildBox1(4).AddNumber 0, arrSudoku(30)
    ucChildBox1(4).AddNumber 1, arrSudoku(31)
    ucChildBox1(4).AddNumber 2, arrSudoku(32)
    ucChildBox1(5).AddNumber 0, arrSudoku(33)
    ucChildBox1(5).AddNumber 1, arrSudoku(34)
    ucChildBox1(5).AddNumber 2, arrSudoku(35)
    ucChildBox1(3).AddNumber 3, arrSudoku(36)
    ucChildBox1(3).AddNumber 4, arrSudoku(37)
    ucChildBox1(3).AddNumber 5, arrSudoku(38)
    ucChildBox1(4).AddNumber 3, arrSudoku(39)
    ucChildBox1(4).AddNumber 4, arrSudoku(40)
    ucChildBox1(4).AddNumber 5, arrSudoku(41)
    ucChildBox1(5).AddNumber 3, arrSudoku(42)
    ucChildBox1(5).AddNumber 4, arrSudoku(43)
    ucChildBox1(5).AddNumber 5, arrSudoku(44)
    ucChildBox1(3).AddNumber 6, arrSudoku(45)
    ucChildBox1(3).AddNumber 7, arrSudoku(46)
    ucChildBox1(3).AddNumber 8, arrSudoku(47)
    ucChildBox1(4).AddNumber 6, arrSudoku(48)
    ucChildBox1(4).AddNumber 7, arrSudoku(49)
    ucChildBox1(4).AddNumber 8, arrSudoku(50)
    ucChildBox1(5).AddNumber 6, arrSudoku(51)
    ucChildBox1(5).AddNumber 7, arrSudoku(52)
    ucChildBox1(5).AddNumber 8, arrSudoku(53)
    ucChildBox1(6).AddNumber 0, arrSudoku(54)
    ucChildBox1(6).AddNumber 1, arrSudoku(55)
    ucChildBox1(6).AddNumber 2, arrSudoku(56)
    ucChildBox1(7).AddNumber 0, arrSudoku(57)
    ucChildBox1(7).AddNumber 1, arrSudoku(58)
    ucChildBox1(7).AddNumber 2, arrSudoku(59)
    ucChildBox1(8).AddNumber 0, arrSudoku(60)
    ucChildBox1(8).AddNumber 1, arrSudoku(61)
    ucChildBox1(8).AddNumber 2, arrSudoku(62)
    ucChildBox1(6).AddNumber 3, arrSudoku(63)
    ucChildBox1(6).AddNumber 4, arrSudoku(64)
    ucChildBox1(6).AddNumber 5, arrSudoku(65)
    ucChildBox1(7).AddNumber 3, arrSudoku(66)
    ucChildBox1(7).AddNumber 4, arrSudoku(67)
    ucChildBox1(7).AddNumber 5, arrSudoku(68)
    ucChildBox1(8).AddNumber 3, arrSudoku(69)
    ucChildBox1(8).AddNumber 4, arrSudoku(70)
    ucChildBox1(8).AddNumber 5, arrSudoku(71)
    ucChildBox1(6).AddNumber 6, arrSudoku(72)
    ucChildBox1(6).AddNumber 7, arrSudoku(73)
    ucChildBox1(6).AddNumber 8, arrSudoku(74)
    ucChildBox1(7).AddNumber 6, arrSudoku(75)
    ucChildBox1(7).AddNumber 7, arrSudoku(76)
    ucChildBox1(7).AddNumber 8, arrSudoku(77)
    ucChildBox1(8).AddNumber 6, arrSudoku(78)
    ucChildBox1(8).AddNumber 7, arrSudoku(79)
    ucChildBox1(8).AddNumber 8, arrSudoku(80)
    
    For i = 0 To 8
        ucChildBox1(i).ShowNumbers
    Next
    
    SetLockedNumbers pLockedNumbers
    HasGame = True
    
End Sub

Private Sub SetLockedNumbers(pLockedNumber As Integer)
    Dim a As Integer, b As Integer, counter As Integer
    Dim locks() As Variant
    locks = LockIndexes(pLockedNumber)
    GameLocks = LockedIndexesString(locks)
    For a = 0 To 8
        For b = 0 To 8
            counter = counter + 1
            ucChildBox1(a).SetLockStatus b, IsLocked(locks, counter)
        Next b
    Next
End Sub

Private Function LockedIndexesString(locks() As Variant) As String
    'loop and add numbers to string with comman delimiter
    'on the first blank then exit
    Dim i As Integer
    Dim Temp As String
    For i = 0 To UBound(locks)
        If Len(CStr(locks(i))) > 0 Then
            Temp = Temp + CStr(locks(i)) & ","
        Else
            GoTo ExitFunction
        End If
    Next
ExitFunction:
    If Len(Temp) > 0 Then
        LockedIndexesString = Mid$(Temp, 1, Len(Temp) - 1)
    Else
        LockedIndexesString = ""
    End If
End Function

Private Function CanSave() As Boolean
    CanSave = False
    If Not modMain.LoggedInUser Is Nothing Then
        If modMain.LoggedInUser.IsValidUser Then
            CanSave = True
        End If
    End If
End Function

Private Function IsLocked(locks() As Variant, number As Integer) As Boolean
    Dim i As Integer
    For i = 0 To 80
        If CInt(locks(i)) = number Then
            IsLocked = True
            Exit Function
        End If
    Next
    IsLocked = False
End Function

'loops through the 81 numbers. Randomly selects which index to lock i.e. are visible on a new game
'All non-locks are set to zero
Private Function LockIndexes(NumberOfLocks As Integer) As Variant()
    Dim locks(80) As Variant
    Dim i As Integer, n As Integer
    Dim num As Integer
    For i = 0 To NumberOfLocks - 1
GetRandomNumber:
        num = RandomInteger(1, 81)
        For n = 0 To NumberOfLocks - 1
            If num = locks(n) Then
                GoTo GetRandomNumber
            End If
        Next
        locks(i) = num
    Next
    LockIndexes = locks
End Function

Private Function RandomInteger(Lowerbound As Integer, Upperbound As Integer) As Integer 'The random number generator code
    RandomInteger = Int((Upperbound - Lowerbound + 1) * Rnd + Lowerbound)
End Function

Private Sub ucChildBox1_HightLightNumbers(Index As Integer, pNumber As Integer)
    Dim a As Integer, b As Integer
    For a = 0 To 8
        For b = 0 To 8
            ucChildBox1(a).CheckNumberMatch b, pNumber
        Next b
    Next
End Sub

'checks if the puzzle is successfully completed
Public Function IsCompleted() As Boolean
    Dim a As Integer, b As Integer
    For a = 0 To 8
        For b = 0 To 8
            If Not ucChildBox1(a).IsFullMatch Then
                IsCompleted = False
                Exit Function
            End If
        Next b
    Next
    IsCompleted = True
End Function

Private Sub ucChildBox1_ResetBoxEvent(Index As Integer)
    Dim a As Integer
    For a = 0 To 8
        ucChildBox1(a).ResetBoxes
    Next a
End Sub
