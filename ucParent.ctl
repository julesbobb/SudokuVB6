VERSION 5.00
Begin VB.UserControl ucParent 
   ClientHeight    =   4665
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   4680
   ScaleHeight     =   4665
   ScaleWidth      =   4680
   Begin Project1.ucChild ucChild1 
      Height          =   1455
      Index           =   0
      Left            =   120
      TabIndex        =   2
      Top             =   120
      Width           =   1455
      _extentx        =   2566
      _extenty        =   2566
   End
   Begin Project1.ucChild ucChild1 
      Height          =   1455
      Index           =   1
      Left            =   1600
      TabIndex        =   0
      Top             =   120
      Width           =   1455
      _extentx        =   2566
      _extenty        =   2566
   End
   Begin Project1.ucChild ucChild1 
      Height          =   1455
      Index           =   2
      Left            =   3090
      TabIndex        =   1
      Top             =   120
      Width           =   1455
      _extentx        =   2566
      _extenty        =   2566
   End
   Begin Project1.ucChild ucChild1 
      Height          =   1455
      Index           =   3
      Left            =   120
      TabIndex        =   5
      Top             =   1600
      Width           =   1455
      _extentx        =   2566
      _extenty        =   2566
   End
   Begin Project1.ucChild ucChild1 
      Height          =   1455
      Index           =   4
      Left            =   1600
      TabIndex        =   4
      Top             =   1600
      Width           =   1455
      _extentx        =   2566
      _extenty        =   2566
   End
   Begin Project1.ucChild ucChild1 
      Height          =   1455
      Index           =   5
      Left            =   3090
      TabIndex        =   3
      Top             =   1600
      Width           =   1455
      _extentx        =   2566
      _extenty        =   2566
   End
   Begin Project1.ucChild ucChild1 
      Height          =   1455
      Index           =   6
      Left            =   120
      TabIndex        =   8
      Top             =   3090
      Width           =   1455
      _extentx        =   2566
      _extenty        =   2566
   End
   Begin Project1.ucChild ucChild1 
      Height          =   1455
      Index           =   7
      Left            =   1600
      TabIndex        =   6
      Top             =   3090
      Width           =   1455
      _extentx        =   2566
      _extenty        =   2566
   End
   Begin Project1.ucChild ucChild1 
      Height          =   1455
      Index           =   8
      Left            =   3090
      TabIndex        =   7
      Top             =   3090
      Width           =   1455
      _extentx        =   2566
      _extenty        =   2566
   End
   Begin VB.Line Line1 
      BorderWidth     =   2
      Index           =   7
      X1              =   4560
      X2              =   4560
      Y1              =   120
      Y2              =   4560
   End
   Begin VB.Line Line1 
      BorderWidth     =   2
      Index           =   6
      X1              =   100
      X2              =   100
      Y1              =   120
      Y2              =   4560
   End
   Begin VB.Line Line1 
      BorderWidth     =   2
      Index           =   5
      X1              =   3070
      X2              =   3070
      Y1              =   120
      Y2              =   4560
   End
   Begin VB.Line Line1 
      BorderWidth     =   2
      Index           =   4
      X1              =   120
      X2              =   4560
      Y1              =   3075
      Y2              =   3075
   End
   Begin VB.Line Line1 
      BorderWidth     =   2
      Index           =   3
      X1              =   120
      X2              =   4560
      Y1              =   1590
      Y2              =   1590
   End
   Begin VB.Line Line1 
      BorderWidth     =   2
      Index           =   2
      X1              =   1590
      X2              =   1590
      Y1              =   120
      Y2              =   4560
   End
   Begin VB.Line Line1 
      BorderWidth     =   2
      Index           =   1
      X1              =   120
      X2              =   4560
      Y1              =   4560
      Y2              =   4560
   End
   Begin VB.Line Line1 
      BorderWidth     =   2
      Index           =   0
      X1              =   90
      X2              =   4560
      Y1              =   90
      Y2              =   90
   End
End
Attribute VB_Name = "ucParent"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private pCurrentIndex As Integer

Private Sub ucChild1_FocusBox(Index As Integer, ChildIndex As Integer, BoxIndex As Integer)
    ucChild1(ChildIndex).SetFocusOnBox (BoxIndex)
End Sub

Private Sub ucChild1_GotFocus(Index As Integer)
    ucChild1.Item(Index).MyIndex = Index
End Sub
