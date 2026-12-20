VERSION 5.00
Begin VB.UserControl ucStopWatch 
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   510
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   1905
   ScaleHeight     =   510
   ScaleWidth      =   1905
   Begin VB.Timer Timer1 
      Left            =   840
      Top             =   720
   End
   Begin VB.Label Label1 
      Alignment       =   1  'Right Justify
      Caption         =   "00:00:00"
      BeginProperty Font 
         Name            =   "Segoe UI"
         Size            =   18
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   480
      Left            =   120
      TabIndex        =   0
      Top             =   0
      Width           =   1575
   End
End
Attribute VB_Name = "ucStopWatch"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Dim hour, minute, second As Integer
Dim StartTime As Date
Dim FinishTime As Date
    
Private Sub Timer1_Timer()
    If second = 59 Then
        second = 0
        If minute = 59 Then
            minute = 0
            hour = hour + 1
        Else
            minute = minute + 1
        End If
    Else
        second = second + 1
    End If
    ShowTime
End Sub

Private Sub ShowTime()
    Label1.Caption = Format(hour, "00") + ":" + Format(minute, "00") + ":" + Format(second, "00")
End Sub

Public Sub StartTimer()
    Timer1.Enabled = True
End Sub

Public Sub StopTimer()
    Timer1.Enabled = False
End Sub

Public Sub ResetTimer()
    hour = 0
    minute = 0
    second = 0
    ShowTime
    Timer1.Enabled = False
    FinishTime = Now
End Sub

Private Sub UserControl_Initialize()
    Timer1.Interval = 1000
    Timer1.Enabled = False
    Reset
End Sub
