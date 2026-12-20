VERSION 5.00
Begin VB.UserControl ucTestBinder 
   ClientHeight    =   525
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   4650
   DataBindingBehavior=   1  'vbSimpleBound
   ScaleHeight     =   525
   ScaleWidth      =   4650
   Begin VB.Label Label1 
      Caption         =   "Label1"
      Height          =   240
      Left            =   75
      TabIndex        =   0
      Top             =   75
      Width           =   4650
   End
End
Attribute VB_Name = "ucTestBinder"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private m_bMyName As String

Public Property Get MyName() As String
Attribute MyName.VB_MemberFlags = "24"

    MyName = m_bMyName

End Property

Public Property Let MyName(ByVal bNewValue As String)

    m_bMyName = bNewValue

End Property
