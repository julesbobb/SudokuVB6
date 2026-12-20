VERSION 5.00
Begin VB.UserControl ucBox 
   Appearance      =   0  'Flat
   BackColor       =   &H80000005&
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   495
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   495
   ScaleHeight     =   495
   ScaleWidth      =   495
   Begin VB.Label lblTopRight 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      Caption         =   "5"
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
      Left            =   360
      TabIndex        =   1
      Top             =   0
      Width           =   180
   End
   Begin VB.Label lblMain 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      Caption         =   "3"
      BeginProperty Font 
         Name            =   "Arial Narrow"
         Size            =   14.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000008&
      Height          =   360
      Left            =   120
      TabIndex        =   2
      Top             =   120
      Width           =   300
   End
   Begin VB.Label lblTopLeft 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      Caption         =   "5"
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
      Left            =   20
      TabIndex        =   0
      Top             =   0
      Width           =   180
   End
End
Attribute VB_Name = "ucBox"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Public Event KeyUpArrow(pDirection As Direction)
Public Event CheckInteger(pNumber As Integer)

Private Const ValidForeColor As Variant = &H80000008
Private Const DuplicateForeColor As Variant = &HFF&

Public Property Let IsDuplicate(ByVal bNewValue As Boolean)
    If bNewValue = True Then
        lblMain.ForeColor = DuplicateForeColor
    Else
        lblMain.ForeColor = ValidForeColor
    End If
End Property


Private Sub UserControl_GotFocus()
    BackColor = &HC0FFFF
    lblMain.BackColor = &HC0FFFF
    lblTopLeft.BackColor = &HC0FFFF
    lblTopRight.BackColor = &HC0FFFF
End Sub

Private Sub UserControl_Initialize()
    lblTopLeft.Caption = ""
    lblTopRight.Caption = ""
    lblMain.Caption = ""
End Sub

Private Sub UserControl_KeyDown(KeyCode As Integer, Shift As Integer)
    If IsNumeric(Chr(KeyCode)) Then
        If Chr(KeyCode) = 0 Then
            Exit Sub
        End If
        lblMain.Caption = Chr(KeyCode)
        RaiseEvent CheckInteger(CInt(Chr(KeyCode)))
        Exit Sub
    End If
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

Private Sub UserControl_KeyPress(KeyAscii As Integer)
    If KeyAscii = Direction.Backspace Then
        lblMain.Caption = ""
    End If
End Sub

Private Sub UserControl_KeyUp(KeyCode As Integer, Shift As Integer)
    If KeyCode = Direction.Delete Then
        lblMain.Caption = ""
    End If
End Sub

Private Sub UserControl_LostFocus()
    BackColor = &H80000005
    lblMain.BackColor = &H80000005
    lblTopLeft.BackColor = &H80000005
    lblTopRight.BackColor = &H80000005
End Sub

Public Property Get number() As Integer
    If IsNumeric(lblMain.Caption) Then
        number = CInt(lblMain.Caption)
    Else
        number = -1
    End If
End Property
