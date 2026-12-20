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

Private Declare Function GetTickCount Lib "kernel32" () As Long

Private ElapsedMilliseconds As Double
Private StartedTick As Double
Private IsRunning As Boolean

Private Sub Timer1_Timer()
    ShowTime
End Sub

Private Sub ShowTime()
    Dim TotalSeconds As Long
    TotalSeconds = ElapsedSeconds
    Label1.Caption = Format$(TotalSeconds \ 3600, "00") & ":" & _
        Format$((TotalSeconds Mod 3600) \ 60, "00") & ":" & Format$(TotalSeconds Mod 60, "00")
End Sub

Public Sub StartTimer()
    If IsRunning Then Exit Sub
    StartedTick = TickCount()
    IsRunning = True
    Timer1.Enabled = True
End Sub

Public Sub StopTimer()
    UpdateElapsed
    IsRunning = False
    Timer1.Enabled = False
    ShowTime
End Sub

Public Property Get ElapsedSeconds() As Long
    UpdateElapsed
    ElapsedSeconds = CLng(Fix(ElapsedMilliseconds / 1000#))
End Property

Public Sub ResetTimer()
    IsRunning = False
    Timer1.Enabled = False
    ElapsedMilliseconds = 0
    ShowTime
End Sub

Private Function TickCount() As Double
    Dim Tick As Long
    Tick = GetTickCount()
    If Tick < 0 Then
        TickCount = CDbl(Tick) + 4294967296#
    Else
        TickCount = CDbl(Tick)
    End If
End Function

Private Sub UpdateElapsed()
    Dim CurrentTick As Double
    Dim Delta As Double
    If Not IsRunning Then Exit Sub
    CurrentTick = TickCount()
    Delta = CurrentTick - StartedTick
    If Delta < 0 Then Delta = Delta + 4294967296#
    ElapsedMilliseconds = ElapsedMilliseconds + Delta
    StartedTick = CurrentTick
End Sub

Private Sub UserControl_Initialize()
    Timer1.Interval = 1000
    ResetTimer
End Sub
