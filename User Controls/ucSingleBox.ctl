VERSION 5.00
Begin VB.UserControl ucSingleBox 
   Appearance      =   0  'Flat
   BackColor       =   &H80000005&
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   720
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   720
   ScaleHeight     =   720
   ScaleWidth      =   720
   Begin VB.Label lblNumber 
      Alignment       =   2  'Center
      BackColor       =   &H80000005&
      Caption         =   ""
      BeginProperty Font 
         Name            =   "Arial Narrow"
         Size            =   30
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   720
      Left            =   0
      TabIndex        =   9
      Top             =   0
      Width           =   720
   End
   Begin VB.Label lblNote 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      Caption         =   "9"
      BeginProperty DataFormat 
         Type            =   1
         Format          =   "0"
         HaveTrueFalseNull=   0
         FirstDayOfWeek  =   0
         FirstWeekOfYear =   0
         LCID            =   2057
         SubFormatType   =   1
      EndProperty
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   6
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   240
      Index           =   8
      Left            =   480
      TabIndex        =   8
      Top             =   480
      Width           =   180
   End
   Begin VB.Label lblNote 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      Caption         =   "8"
      BeginProperty DataFormat 
         Type            =   1
         Format          =   "0"
         HaveTrueFalseNull=   0
         FirstDayOfWeek  =   0
         FirstWeekOfYear =   0
         LCID            =   2057
         SubFormatType   =   1
      EndProperty
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   6
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   240
      Index           =   7
      Left            =   240
      TabIndex        =   7
      Top             =   480
      Width           =   180
   End
   Begin VB.Label lblNote 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      Caption         =   "7"
      BeginProperty DataFormat 
         Type            =   1
         Format          =   "0"
         HaveTrueFalseNull=   0
         FirstDayOfWeek  =   0
         FirstWeekOfYear =   0
         LCID            =   2057
         SubFormatType   =   1
      EndProperty
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   6
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   240
      Index           =   6
      Left            =   0
      TabIndex        =   6
      Top             =   480
      Width           =   180
   End
   Begin VB.Label lblNote 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      Caption         =   "6"
      BeginProperty DataFormat 
         Type            =   1
         Format          =   "0"
         HaveTrueFalseNull=   0
         FirstDayOfWeek  =   0
         FirstWeekOfYear =   0
         LCID            =   2057
         SubFormatType   =   1
      EndProperty
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   6
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   240
      Index           =   5
      Left            =   480
      TabIndex        =   5
      Top             =   240
      Width           =   180
   End
   Begin VB.Label lblNote 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      Caption         =   "5"
      BeginProperty DataFormat 
         Type            =   1
         Format          =   "0"
         HaveTrueFalseNull=   0
         FirstDayOfWeek  =   0
         FirstWeekOfYear =   0
         LCID            =   2057
         SubFormatType   =   1
      EndProperty
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   6
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   240
      Index           =   4
      Left            =   240
      TabIndex        =   4
      Top             =   240
      Width           =   180
   End
   Begin VB.Label lblNote 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      Caption         =   "4"
      BeginProperty DataFormat 
         Type            =   1
         Format          =   "0"
         HaveTrueFalseNull=   0
         FirstDayOfWeek  =   0
         FirstWeekOfYear =   0
         LCID            =   2057
         SubFormatType   =   1
      EndProperty
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   6
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   240
      Index           =   3
      Left            =   0
      TabIndex        =   3
      Top             =   240
      Width           =   180
   End
   Begin VB.Label lblNote 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      Caption         =   "3"
      BeginProperty DataFormat 
         Type            =   1
         Format          =   "0"
         HaveTrueFalseNull=   0
         FirstDayOfWeek  =   0
         FirstWeekOfYear =   0
         LCID            =   2057
         SubFormatType   =   1
      EndProperty
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   6
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   240
      Index           =   2
      Left            =   480
      TabIndex        =   2
      Top             =   0
      Width           =   180
   End
   Begin VB.Label lblNote 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      Caption         =   "2"
      BeginProperty DataFormat 
         Type            =   1
         Format          =   "0"
         HaveTrueFalseNull=   0
         FirstDayOfWeek  =   0
         FirstWeekOfYear =   0
         LCID            =   2057
         SubFormatType   =   1
      EndProperty
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   6
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   240
      Index           =   1
      Left            =   240
      TabIndex        =   1
      Top             =   0
      Width           =   180
   End
   Begin VB.Label lblNote 
      Alignment       =   2  'Center
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      Caption         =   "1"
      BeginProperty DataFormat 
         Type            =   1
         Format          =   "0"
         HaveTrueFalseNull=   0
         FirstDayOfWeek  =   0
         FirstWeekOfYear =   0
         LCID            =   2057
         SubFormatType   =   1
      EndProperty
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   6
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   240
      Index           =   0
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   180
   End
End
Attribute VB_Name = "ucSingleBox"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Public Event KeyUpArrow(pDirection As Direction)
Public Event CheckInteger(pNumber As Integer)
Public Event HightLightNumber(pNumber As Integer)
Public Event ResetBoxEvent()
Public Event CheckWin()
Public Event MoveMade(ByVal OldValue As Integer, ByVal NewValue As Integer, Cancel As Boolean)
Private Const ValidForeColor As Variant = &H80000008
Private Const DuplicateForeColor As Variant = &HFF&
Private SolutionNumber As Integer
Private Const ForeColorBlank As Variant = &H80000012
Private Const ForeColorNumber As Variant = &HC0C0&
Private Const HasNumberBackColor As Variant = &HC0FFFF
Private Const NoNumberBackColor As Variant = &H80000005

Private Const IsLockedForeColor As Variant = &H8000000D
Private pIsLocked As Boolean

Public Property Get IsLocked() As Boolean

    IsLocked = pIsLocked

End Property

Public Property Let IsLocked(ByVal bNewValue As Boolean)
    pIsLocked = bNewValue
    If bNewValue = True Then
       ' SetBackColor (IsLockedForeColor)
        lblNumber.ForeColor = IsLockedForeColor
    Else
        SetBackColor (NoNumberBackColor)
        lblNumber.Caption = ""
    End If
End Property

Public Property Let IsDuplicate(ByVal bNewValue As Boolean)
    If Not IsLocked Then
        If bNewValue = True Then
            lblNumber.ForeColor = DuplicateForeColor
        Else
            lblNumber.ForeColor = ValidForeColor
        End If
    End If
End Property

Private Sub UserControl_GotFocus()
    Appearance = 1 '3D
    SetColor
'    If IsNumeric(lblNumber.Caption) Then
'    End If
End Sub

Public Sub CheckNumberMatch(number As Integer)
    If IsNumeric(lblNumber.Caption) Then
        If CInt(lblNumber.Caption) = number Then
            SetBackColor (HasNumberBackColor)
        Else
            SetBackColor (NoNumberBackColor)
        End If
    Else
        SetBackColor (NoNumberBackColor)
    End If
End Sub

Private Sub SetColor()
    If IsNumeric(lblNumber.Caption) Then
        RaiseEvent HightLightNumber(CInt(lblNumber.Caption))
    Else
        lblNumber.ForeColor = ForeColorBlank
        RaiseEvent ResetBoxEvent
    End If
End Sub

Public Sub ResetBox()
    SetBackColor (NoNumberBackColor)
End Sub


Private Sub UserControl_Initialize()
    HideAllNotes
End Sub

Private Sub UserControl_KeyPress(KeyAscii As Integer)
    If KeyAscii = Direction.Backspace And IsLocked = False Then
        If IsNote Then
            HideAllNotes
        Else
            ClearBox
        End If
    End If
End Sub

Private Sub ClearBox()
    Dim Cancel As Boolean
    If IsNumeric(lblNumber.Caption) Then
        RaiseEvent MoveMade(CInt(lblNumber.Caption), 0, Cancel)
        If Cancel Then Exit Sub
    End If
    lblNumber.Caption = ""
    SetBackColor (NoNumberBackColor)
End Sub

Private Sub UserControl_KeyUp(KeyCode As Integer, Shift As Integer)
    If KeyCode = Direction.Delete And IsLocked = False Then
        If IsNote Then
            HideAllNotes
        Else
            ClearBox
        End If
    End If
End Sub

Private Sub UserControl_LostFocus()
    SetBackColor (NoNumberBackColor)
    Appearance = 0 'Flat
End Sub

Private Sub SetBackColor(color As Variant)
    Dim i As Integer
    For i = 0 To 8
        lblNote(i).BackColor = color
    Next
    lblNumber.BackColor = color
    BackColor = color
End Sub

Private Sub UserControl_KeyDown(KeyCode As Integer, Shift As Integer)
    Dim number As Integer
    Dim OldValue As Integer
    Dim Cancel As Boolean

    If IsNumeric(Chr(KeyCode)) Or (KeyCode >= 96 And KeyCode <= 105) Then
        If IsLocked Then Exit Sub

        If IsNumeric(Chr(KeyCode)) Then
            number = CInt(Chr(KeyCode))
        Else
            number = KeyCode - 96
        End If
        If number = 0 Then
            Exit Sub
        End If
        
        If Not IsNote And Not IsLocked Then
            If IsNumeric(lblNumber.Caption) Then OldValue = CInt(lblNumber.Caption)
            If OldValue <> number Then
                RaiseEvent MoveMade(OldValue, number, Cancel)
                If Cancel Then Exit Sub
            End If
        End If
        lblNumber.Visible = Not IsNote
        If IsNote And IsLocked = False Then
            lblNote(number - 1).Visible = Not lblNote(number - 1).Visible
        Else
            'ensure all notes as invisible
            HideAllNotes
            If IsLocked = False Then
                lblNumber.Caption = number
                RaiseEvent CheckWin
            End If
            SetColor
        End If
        RaiseEvent CheckInteger(CInt(Chr(KeyCode)))
        Exit Sub
    End If
    
CheckDirection:
     Select Case KeyCode
        Case CInt(Direction.Up)
            RaiseEvent KeyUpArrow(Up)
        Case CInt(Direction.Down)
            RaiseEvent KeyUpArrow(Down)
        Case CInt(Direction.Left)
            RaiseEvent KeyUpArrow(Left)
        Case CInt(Direction.Right)
            RaiseEvent KeyUpArrow(Right)
    End Select
     
End Sub

Private Sub HideAllNotes()
    Dim i As Integer
    For i = 0 To 8
        lblNote(i).Visible = False
    Next
End Sub

Public Property Let SetNumber(ByVal iNewValue As Integer)

    SolutionNumber = iNewValue
    HideAllNotes
    lblNumber.Visible = True
    
    'Unlock
    lblNumber.Enabled = True

End Property

Public Function IsMatch() As Boolean
    If Not IsNumeric(lblNumber.Caption) Then
        IsMatch = False
    ElseIf lblNumber.Caption <> SolutionNumber Then
        IsMatch = False
    Else
        IsMatch = True
    End If
End Function

Public Sub ShowSolutionNumber()
    lblNumber.Caption = SolutionNumber
End Sub

Public Property Get GetInput() As String
    GetInput = lblNumber.Caption
End Property

Public Property Get IsBlank() As Boolean
    IsBlank = lblNumber.Caption = ""
End Property

Public Property Get number() As Integer
    If IsNumeric(lblNumber.Caption) Then
        number = CInt(lblNumber.Caption)
    Else
        number = -1
    End If
End Property

Public Property Get Enabled() As Boolean
    Enabled = lblNumber.Enabled
End Property

Public Property Let Enabled(ByVal value As Boolean)
    lblNumber.Enabled = value
    Dim i As Integer
    For i = 0 To 8
        lblNote(i).Enabled = value
    Next
End Property


