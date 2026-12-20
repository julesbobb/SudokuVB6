VERSION 5.00
Begin VB.UserControl ucChildBox 
   ClientHeight    =   2190
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   2040
   ScaleHeight     =   2190
   ScaleWidth      =   2040
   Begin Sudoku.ucSingleBox ucSingleBox1 
      Height          =   735
      Index           =   0
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   690
      _ExtentX        =   1217
      _ExtentY        =   1296
   End
   Begin Sudoku.ucSingleBox ucSingleBox1 
      Height          =   735
      Index           =   1
      Left            =   675
      TabIndex        =   1
      Top             =   0
      Width           =   690
      _ExtentX        =   1217
      _ExtentY        =   1296
   End
   Begin Sudoku.ucSingleBox ucSingleBox1 
      Height          =   735
      Index           =   2
      Left            =   1350
      TabIndex        =   2
      Top             =   0
      Width           =   690
      _ExtentX        =   1217
      _ExtentY        =   1296
   End
   Begin Sudoku.ucSingleBox ucSingleBox1 
      Height          =   735
      Index           =   3
      Left            =   0
      TabIndex        =   3
      Top             =   720
      Width           =   690
      _ExtentX        =   1217
      _ExtentY        =   1296
   End
   Begin Sudoku.ucSingleBox ucSingleBox1 
      Height          =   735
      Index           =   4
      Left            =   675
      TabIndex        =   4
      Top             =   720
      Width           =   690
      _ExtentX        =   1217
      _ExtentY        =   1296
   End
   Begin Sudoku.ucSingleBox ucSingleBox1 
      Height          =   735
      Index           =   5
      Left            =   1350
      TabIndex        =   5
      Top             =   720
      Width           =   690
      _ExtentX        =   1217
      _ExtentY        =   1296
   End
   Begin Sudoku.ucSingleBox ucSingleBox1 
      Height          =   735
      Index           =   6
      Left            =   0
      TabIndex        =   6
      Top             =   1440
      Width           =   690
      _ExtentX        =   1217
      _ExtentY        =   1296
   End
   Begin Sudoku.ucSingleBox ucSingleBox1 
      Height          =   735
      Index           =   7
      Left            =   675
      TabIndex        =   7
      Top             =   1440
      Width           =   690
      _ExtentX        =   1217
      _ExtentY        =   1296
   End
   Begin Sudoku.ucSingleBox ucSingleBox1 
      Height          =   735
      Index           =   8
      Left            =   1350
      TabIndex        =   8
      Top             =   1440
      Width           =   690
      _ExtentX        =   1217
      _ExtentY        =   1296
   End
End
Attribute VB_Name = "ucChildBox"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Dim i As Integer

Private m_bMyIndex As Integer
Private Boxes(8) As Integer
Private IsEnabled As Boolean

Public Event FocusBox(ChildIndex As Integer, BoxIndex As Integer)
Public Event HightLightNumbers(pNumber As Integer)
Public Event ResetBoxEvent()

Private m_bBoxItem As Boolean
Public Event CheckWin()
Public Event MoveMade(ByVal BoxIndex As Integer, ByVal OldValue As Integer, ByVal NewValue As Integer, Cancel As Boolean)

Private Sub ucSingleBox1_MoveMade(Index As Integer, ByVal OldValue As Integer, ByVal NewValue As Integer, Cancel As Boolean)
    RaiseEvent MoveMade(Index, OldValue, NewValue, Cancel)
End Sub

Public Property Get InputAt(Index As Integer) As String
    InputAt = ucSingleBox1(Index).GetInput
End Property

Public Property Get MyIndex() As Integer

    MyIndex = m_bMyIndex

End Property

Public Property Let MyIndex(ByVal bNewValue As Integer)

    m_bMyIndex = bNewValue

End Property

Public Property Get Enabled() As Boolean
    Enabled = IsEnabled
End Property

Public Property Let Enabled(ByVal value As Boolean)
    Dim i As Integer
    IsEnabled = value
    For i = 0 To 8
        ucSingleBox1(i).Enabled = value
    Next
End Property



Public Sub SetLockStatus(Index As Integer, locked As Boolean)
    ucSingleBox1(Index).IsLocked = locked
End Sub

Public Sub AddNumber(Index As Integer, number As Variant)
    Boxes(Index) = CInt(number)
    ucSingleBox1(Index).SetNumber = CInt(number)
End Sub

Public Sub ShowNumbers()
    Dim i As Integer
    For i = 0 To 8
        ucSingleBox1(i).ShowSolutionNumber
    Next
End Sub

'loops the boxes and checks of all numbers are correct
 'default to true. any false then exit
Public Function IsFullMatch() As Boolean
    Dim i As Integer
    Dim result As Boolean
    result = True
    For i = 0 To 8
        If Not ucSingleBox1(i).IsMatch Then
            IsFullMatch = False
            Exit Function
        End If
    Next
    IsFullMatch = True
End Function

Public Sub ResetBoxes()
    Dim i As Integer
    For i = 0 To 8
        ucSingleBox1(i).ResetBox
    Next
End Sub

Private Sub ucSingleBox1_CheckInteger(Index As Integer, pNumber As Integer)
    For i = 0 To 8
        If i <> Index Then
            If ucSingleBox1(i).number = pNumber Then
                ucSingleBox1(Index).IsDuplicate = True
                Exit Sub
            End If
        End If
    Next
    'it got this far, so is valid
    ucSingleBox1(Index).IsDuplicate = False
End Sub

Private Sub ucSingleBox1_CheckWin(Index As Integer)
    RaiseEvent CheckWin
End Sub

Private Sub ucSingleBox1_HightLightNumber(Index As Integer, pNumber As Integer)
    RaiseEvent HightLightNumbers(pNumber)
End Sub

Public Sub CheckNumberMatch(Index As Integer, number As Integer)
    ucSingleBox1(Index).CheckNumberMatch (number)
End Sub

Private Sub ucSingleBox1_KeyUpArrow(Index As Integer, pDirection As Direction)
    Select Case pDirection
        Case Direction.Down
            DownArrow (Index)
        Case Direction.Up
            UpArrow (Index)
        Case Direction.Left
            LeftArrow (Index)
        Case Direction.Right
            RightArrow (Index)
    End Select
End Sub

Private Sub UpArrow(Index As Integer)
    If MyIndex <> BoxIndex.TopLeft And MyIndex <> BoxIndex.TopMiddle And MyIndex <> BoxIndex.TopRight Then
        If Index = BoxIndex.TopLeft Then
            RaiseEvent FocusBox(MyIndex - 3, BoxIndex.BottomLeft)
        End If
        If Index = BoxIndex.TopMiddle Then
            'this is the top middle box. Based on MyIndex, see if it has another box to the right
            'if so then raise FocusBox event
            RaiseEvent FocusBox(MyIndex - 3, BoxIndex.BottomMiddle)
        End If
        If Index = BoxIndex.TopRight Then
            'this is the top right box. Based on MyIndex, see if it has another box to the right
            'if so then raise FocusBox event
            RaiseEvent FocusBox(MyIndex - 3, BoxIndex.BottomRight)
        End If
    End If
    
    If Index = 3 Then
        ucSingleBox1(0).SetFocus
    End If
    If Index = 4 Then
        ucSingleBox1(1).SetFocus
    End If
    If Index = 5 Then
        ucSingleBox1(2).SetFocus
    End If
    If Index = 6 Then
        ucSingleBox1(3).SetFocus
    End If
    If Index = 7 Then
        ucSingleBox1(4).SetFocus
    End If
    If Index = 8 Then
        ucSingleBox1(5).SetFocus
    End If

End Sub

Private Sub LeftArrow(Index As Integer)
     If MyIndex <> BoxIndex.TopLeft And MyIndex <> BoxIndex.MiddleLeft And MyIndex <> BoxIndex.BottomLeft Then
        If Index = BoxIndex.TopLeft Then
            'this is the top right box. Based on MyIndex, see if it has another box to the right
            'if so then raise FocusBox event
            RaiseEvent FocusBox(MyIndex - 1, BoxIndex.TopRight)
        End If
        If Index = BoxIndex.MiddleLeft Then
            'this is the middle right box. Based on MyIndex, see if it has another box to the right
            'if so then raise FocusBox event
            RaiseEvent FocusBox(MyIndex - 1, BoxIndex.MiddleRight)
        End If
        If Index = BoxIndex.BottomLeft Then
            'this is the bottom right box. Based on MyIndex, see if it has another box to the right
            'if so then raise FocusBox event
            RaiseEvent FocusBox(MyIndex - 1, BoxIndex.BottomRight)
        End If
     End If

    If Index = 1 Then
        ucSingleBox1(0).SetFocus
    End If
    If Index = 2 Then
        ucSingleBox1(1).SetFocus
    End If
    If Index = 4 Then
        ucSingleBox1(3).SetFocus
    End If
    If Index = 5 Then
        ucSingleBox1(4).SetFocus
    End If
    If Index = 7 Then
        ucSingleBox1(6).SetFocus
    End If
    If Index = 8 Then
        ucSingleBox1(7).SetFocus
    End If
End Sub

Public Sub SetFocusOnBox(Index As Integer)
    ucSingleBox1(Index).SetFocus
End Sub

Private Sub RightArrow(Index As Integer)
     If MyIndex <> BoxIndex.TopRight And MyIndex <> BoxIndex.MiddleRight And MyIndex <> BoxIndex.BottomRight Then
        If Index = BoxIndex.TopRight Then
            'this is the top right box. Based on MyIndex, see if it has another box to the right
            'if so then raise FocusBox event
            RaiseEvent FocusBox(MyIndex + 1, BoxIndex.TopLeft)
        End If
        If Index = BoxIndex.MiddleRight Then
            'this is the middle right box. Based on MyIndex, see if it has another box to the right
            'if so then raise FocusBox event
            RaiseEvent FocusBox(MyIndex + 1, BoxIndex.MiddleLeft)
        End If
        If Index = BoxIndex.BottomRight Then
            'this is the bottom right box. Based on MyIndex, see if it has another box to the right
            'if so then raise FocusBox event
            RaiseEvent FocusBox(MyIndex + 1, BoxIndex.BottomLeft)
        End If
     End If

    If Index = 0 Then
        ucSingleBox1(1).SetFocus
    End If
    If Index = 1 Then
        ucSingleBox1(2).SetFocus
    End If
        
    If Index = 3 Then
        ucSingleBox1(4).SetFocus
    End If
    If Index = 4 Then
        ucSingleBox1(5).SetFocus
    End If
    If Index = 6 Then
        ucSingleBox1(7).SetFocus
    End If
    If Index = 7 Then
        ucSingleBox1(8).SetFocus
    End If
End Sub

Private Sub DownArrow(Index As Integer)
    If MyIndex <> BoxIndex.BottomLeft And MyIndex <> BoxIndex.BottomMiddle And MyIndex <> BoxIndex.BottomRight Then
        If Index = BoxIndex.BottomLeft Then
            'this is the top right box. Based on MyIndex, see if it has another box to the right
            'if so then raise FocusBox event
            RaiseEvent FocusBox(MyIndex + 3, BoxIndex.TopLeft)
        End If
        If Index = BoxIndex.BottomMiddle Then
            'this is the middle right box. Based on MyIndex, see if it has another box to the right
            'if so then raise FocusBox event
            RaiseEvent FocusBox(MyIndex + 3, BoxIndex.TopMiddle)
        End If
        If Index = BoxIndex.BottomRight Then
            'this is the bottom right box. Based on MyIndex, see if it has another box to the right
            'if so then raise FocusBox event
            RaiseEvent FocusBox(MyIndex + 3, BoxIndex.TopRight)
        End If
     End If
    
    If Index = 0 Then
        ucSingleBox1(3).SetFocus
    End If
    If Index = 1 Then
        ucSingleBox1(4).SetFocus
    End If
    If Index = 2 Then
        ucSingleBox1(5).SetFocus
    End If
    If Index = 3 Then
        ucSingleBox1(6).SetFocus
    End If
    If Index = 4 Then
        ucSingleBox1(7).SetFocus
    End If
    If Index = 5 Then
        ucSingleBox1(8).SetFocus
    End If
End Sub

Private Sub ucSingleBox1_ResetBoxEvent(Index As Integer)
    RaiseEvent ResetBoxEvent
End Sub


