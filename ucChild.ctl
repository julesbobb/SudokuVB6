VERSION 5.00
Begin VB.UserControl ucChild 
   Appearance      =   0  'Flat
   BackColor       =   &H80000005&
   ClientHeight    =   1470
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   1470
   ScaleHeight     =   1470
   ScaleWidth      =   1470
   Begin Project1.ucBox ucBox1 
      Height          =   495
      Index           =   0
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   495
      _ExtentX        =   2566
      _ExtentY        =   1508
   End
   Begin Project1.ucBox ucBox1 
      Height          =   495
      Index           =   1
      Left            =   480
      TabIndex        =   1
      Top             =   0
      Width           =   495
      _ExtentX        =   2566
      _ExtentY        =   1508
   End
   Begin Project1.ucBox ucBox1 
      Height          =   495
      Index           =   2
      Left            =   960
      TabIndex        =   2
      Top             =   0
      Width           =   495
      _ExtentX        =   2566
      _ExtentY        =   1508
   End
   Begin Project1.ucBox ucBox1 
      Height          =   495
      Index           =   3
      Left            =   0
      TabIndex        =   3
      Top             =   480
      Width           =   495
      _ExtentX        =   2566
      _ExtentY        =   1508
   End
   Begin Project1.ucBox ucBox1 
      Height          =   495
      Index           =   4
      Left            =   480
      TabIndex        =   4
      Top             =   480
      Width           =   495
      _ExtentX        =   2566
      _ExtentY        =   1508
   End
   Begin Project1.ucBox ucBox1 
      Height          =   495
      Index           =   5
      Left            =   960
      TabIndex        =   5
      Top             =   480
      Width           =   495
      _ExtentX        =   2566
      _ExtentY        =   1508
   End
   Begin Project1.ucBox ucBox1 
      Height          =   495
      Index           =   6
      Left            =   0
      TabIndex        =   6
      Top             =   960
      Width           =   495
      _ExtentX        =   2566
      _ExtentY        =   1508
   End
   Begin Project1.ucBox ucBox1 
      Height          =   495
      Index           =   7
      Left            =   480
      TabIndex        =   7
      Top             =   960
      Width           =   495
      _ExtentX        =   2566
      _ExtentY        =   1508
   End
   Begin Project1.ucBox ucBox1 
      Height          =   495
      Index           =   8
      Left            =   960
      TabIndex        =   8
      Top             =   960
      Width           =   495
      _ExtentX        =   2566
      _ExtentY        =   1508
   End
End
Attribute VB_Name = "ucChild"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Dim i As Integer

Private m_bMyIndex As Integer
Public Event FocusBox(ChildIndex As Integer, BoxIndex As Integer)

Public Property Get MyIndex() As Integer

    MyIndex = m_bMyIndex

End Property

Public Property Let MyIndex(ByVal bNewValue As Integer)

    m_bMyIndex = bNewValue

End Property


Private Sub ucBox1_CheckInteger(Index As Integer, pNumber As Integer)
    For i = 0 To 8
        If i <> Index Then
            If ucBox1(i).Number = pNumber Then
                ucBox1(Index).IsDuplicate = True
                Exit Sub
            End If
        End If
    Next
    'it got this far, so is valid
    ucBox1(Index).IsDuplicate = False
End Sub

Private Sub ucBox1_KeyUpArrow(Index As Integer, pDirection As Direction)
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
        ucBox1(0).SetFocus
    End If
    If Index = 4 Then
        ucBox1(1).SetFocus
    End If
    If Index = 5 Then
        ucBox1(2).SetFocus
    End If
    If Index = 6 Then
        ucBox1(3).SetFocus
    End If
    If Index = 7 Then
        ucBox1(4).SetFocus
    End If
    If Index = 8 Then
        ucBox1(5).SetFocus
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
        ucBox1(0).SetFocus
    End If
    If Index = 2 Then
        ucBox1(1).SetFocus
    End If
    If Index = 4 Then
        ucBox1(3).SetFocus
    End If
    If Index = 5 Then
        ucBox1(4).SetFocus
    End If
    If Index = 7 Then
        ucBox1(6).SetFocus
    End If
    If Index = 8 Then
        ucBox1(7).SetFocus
    End If
End Sub

Public Sub SetFocusOnBox(Index As Integer)
    ucBox1(Index).SetFocus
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
        ucBox1(1).SetFocus
    End If
    If Index = 1 Then
        ucBox1(2).SetFocus
    End If
        
    If Index = 3 Then
        ucBox1(4).SetFocus
    End If
    If Index = 4 Then
        ucBox1(5).SetFocus
    End If
    If Index = 6 Then
        ucBox1(7).SetFocus
    End If
    If Index = 7 Then
        ucBox1(8).SetFocus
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
        ucBox1(3).SetFocus
    End If
    If Index = 1 Then
        ucBox1(4).SetFocus
    End If
    If Index = 2 Then
        ucBox1(5).SetFocus
    End If
    If Index = 3 Then
        ucBox1(6).SetFocus
    End If
    If Index = 4 Then
        ucBox1(7).SetFocus
    End If
    If Index = 5 Then
        ucBox1(8).SetFocus
    End If
End Sub


