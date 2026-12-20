Attribute VB_Name = "modMain"
Option Explicit

'test
Public Const MyConnectionString As String = "Provider=SQLOLEDB.1;Integrated Security=SSPI;Persist Security Info=False;Initial Catalog=MyDiary;Data Source=LAPTOP-U39I8EGM\SQLEXPRESS"

Private m_sConnectionString As String
Private m_bLoggedInUser As User


Public Enum Direction
    Up = 38
    Down = 40
    Left = 37
    Right = 39
    Backspace = 8
    Delete = 46
End Enum

Public Enum BoxIndex
    TopLeft = 0
    TopMiddle = 1
    TopRight = 2
    MiddleLeft = 3
    Centre = 4
    MiddleRight = 5
    BottomLeft = 6
    BottomMiddle = 7
    BottomRight = 8
End Enum

Public Enum Difficulty
    VeryEasy = 44
    Easy = 41
    Medium = 38
    Hard = 33
    Expert = 30
End Enum


'Used to determine if the user is making a note
Private m_bIsNote As Boolean

Public Property Get IsNote() As Boolean

    IsNote = m_bIsNote

End Property

Public Property Let IsNote(ByVal bNewValue As Boolean)

    m_bIsNote = bNewValue

End Property


Public Property Get ConnectionString() As String

    ConnectionString = m_sConnectionString

End Property

Public Property Let ConnectionString(ByVal sNewValue As String)

    m_sConnectionString = sNewValue

End Property

'returns the max primary key of the table
'this is used after inserts so there should always be a result
Public Function MaxID(tableName As String, primaryKeyName As String) As Integer
    MaxID = DbInstance.GetFirstRecord("Select MAX(" & primaryKeyName & ") FROM [" & tableName & "]", adCmdText)
End Function


Public Function DbInstance() As SqlServer
    Dim db As New SqlServer
    db.ConnectionString = "Provider=SQLOLEDB.1;Integrated Security=SSPI;Persist Security Info=False;Initial Catalog=Suduko;Data Source=JULESCF54\SQLEXPRESS"
    db.SetUpCommand
    Set DbInstance = db
End Function

Public Property Get LoggedInUser() As User

    Set LoggedInUser = m_bLoggedInUser

End Property

Public Property Let LoggedInUser(ByVal bNewValue As User)

    Set m_bLoggedInUser = bNewValue

End Property
