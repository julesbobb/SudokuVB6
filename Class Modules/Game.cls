VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "Sudoku"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'#############################################################################
'This demo project shows how you can create random Sudoku puzzles on the fly.
'The algorithm is based on a very simple principle :
'   - seek a cell with least candidates
'   - fill the cell with one randomly selected candidate
'   - loop until you have all the 81 symbols filled in
'That's it !
'
'Feel free to use this code as you wish in your projects. I made this public
'because there are apparently not too many Sudoku creation algorithms available
'in the web. There must be other ways to do the same thing, so if you invent
'a smarter one - I would be interested to know about it.
'
'(c)2006 - arto.schroderus@pp.inet.fi
'
'#############################################################################
Option Explicit

Public arrSudoku() As Integer 'Array to hold the created Sudoku

Public Function ListCandidates(ArrayIndex As Integer) As String

Dim i As Integer, j As Integer, k As Integer
Dim RowIndex As Integer, ColumnIndex As Integer
Dim BoxStartIndex, inx As Integer, arrSS() As Boolean

ReDim arrSS(9) 'Boolean array : True=Symbol reserved, False=Possible Candidate
'Convert array index into a table index
RowIndex = Int(ArrayIndex / 9)
ColumnIndex = ArrayIndex - (RowIndex * 9)

For j = 1 To 9 'Loop symbols 1 to 9
    arrSS(j) = False 'default
    'Check Puzzle Row for available candidates
    For i = (RowIndex * 9) To ((RowIndex * 9) + 8)
      If arrSudoku(i) = j Then
        arrSS(j) = True 'Reserved
      End If
    Next
    'Check Puzzle Column for available candidates
    For i = ColumnIndex To (72 + ColumnIndex) Step 9
      If arrSudoku(i) = j Then
        arrSS(j) = True 'Reserved
      End If
    Next
Next

'Check Box (3*3 grid) for available candidates
BoxStartIndex = (Int(ArrayIndex / 27) * 27) + (Int(ColumnIndex / 3) * 3)

For i = 0 To 2 'Row counter
  For j = 0 To 2 'Column counter
     inx = BoxStartIndex + (i * 9) + j
     For k = 1 To 9 'Loop symbols 1 to 9
        If arrSudoku(inx) = k Then
            arrSS(k) = True 'Reserved
        End If
     Next
  Next
Next
    
'Return candidates in a string
For i = 1 To 9
    If arrSS(i) = False Then ListCandidates = ListCandidates & i
Next

End Function

Public Sub CreateSudoku()

Dim i As Integer, j As Integer, LeastInCell As Integer, Least As Integer
Dim CandidateCount As Integer, Candidates As String, Temp As String
Dim SymbolCounter As Integer

Do
  ReDim arrSudoku(80) 'Clear the Sudoku Array
  SymbolCounter = 0 'Reset symbol counter
  For j = 1 To 81 'We need all the 81 symbols for a standard 9*9 Sudoku
    Least = 10 'Seed value (higher than nbr of possible candidates, i.e. 9)
    For i = 0 To 80 'Loop Sudoku array to find a cell w/ lowest nbr of candidates
      If arrSudoku(i) = 0 Then 'Empty cell - check the candidates
         Temp = ListCandidates(i) 'Save found candidates in a temp string
         CandidateCount = Len(Temp) 'Check the number of found candidates
         '----------------------------------------------------------------
         'In a case no candidates are found, we have a conflicting
         'situation, i.e. puzzle is not valid - let's skip the loop
         'and try again
         If CandidateCount = 0 Then GoTo OOPS
         '----------------------------------------------------------------
         If CandidateCount < Least Then 'Cell has lower nbr of candidates
             Least = CandidateCount 'Save lowest candidate count
             Candidates = Temp 'Save found Candidates string
             LeastInCell = i 'Save array index
         End If
      End If
    Next 'Sudoku array index
    'Update the Sudoku array
    Select Case Len(Candidates)
        'One candidate found, we have to use that
        Case 1: arrSudoku(LeastInCell) = Candidates
        'Several candidates, let's pick one randomly
        Case Else: arrSudoku(LeastInCell) = Val(Mid(Candidates, Rand(1, Least), 1))
    End Select
  Next
  'Check the number of symbols found so far ...
  For i = 0 To 80
    If arrSudoku(i) > 0 Then SymbolCounter = SymbolCounter + 1
  Next
OOPS:
  'Loop until when we have all the symbols filled in
Loop Until SymbolCounter = 81

'--------------------------------------------------------------------------
'Now we should have a solved Sudoku stored in an array. Replace the following
'code depending on how you will implement your game GUI. In this demo we will
'fill the Sudoku grid (TextBox control array) with symbols on Form1
'For i = 0 To 80
'    Form1.txtSymbol(i) = arrSudoku(i)
'Next
'--------------------------------------------------------------------------

End Sub
Public Function Rand(ByVal Low As Long, ByVal High As Long) As Long

'Returns a random number from a given range (Low, High)
Randomize Time
Rand = Int((High - Low + 1) * Rnd) + Low

End Function


