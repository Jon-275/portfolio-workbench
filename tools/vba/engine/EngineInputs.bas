Attribute VB_Name = "EngineInputs"
Option Explicit

' The typed store of the raw inputs. Kernel code: it touches no sheet and no file.
'
' A loader adds each block and puts every cell in as its own type: a number as a Double,
' a text as a String, a logical value as a Boolean. A cell nobody put stays blank. The
' sheet reader loads from Range.Value2 blocks, and the parity harness loads from the
' exact transport, so the kernel reads the same arrays on both routes. Reading a cell as
' a type it does not hold is an error, never a silent zero.

Private Const BLOCK_LIMIT As Long = 10
Private Const CELL_LIMIT As Long = 1000000

Private mBlockTotal As Long
Private mCellTotal As Long
Private mLabel(1 To 10) As String
Private mRows(1 To 10) As Long
Private mColumns(1 To 10) As Long
Private mStart(1 To 10) As Long
Private mKind() As Long
Private mNumber() As Double
Private mText() As String

' Stop with the engine's error number and a plain reason.
' Rule: an input that cannot be used stops the run, and no result changes.
' Source: record:run-states-and-invariants
Private Sub Refuse(ByVal reason As String)
    Err.Raise ENGINE_ERROR, "EngineInputs", reason
End Sub

' Tell the engine that the raw inputs have changed.
' Rule: any raw input edit retires the previous base and its conversion openings.
' Source: record:the-year-opening-in-vba
Private Sub InputsChanged()
    EnginePlan_Reset
End Sub

' Forget every block.
' Rule: new inputs start from an empty store, and the results of the old ones are retired.
' Source: record:written-rows-close-the-display-boundary
Public Sub EngineInputs_Clear()
    InputsChanged
    mBlockTotal = 0
    mCellTotal = 0
End Sub

' Add a block of blank cells and return its index.
' Rule: every cell starts blank, so a cell that nobody loads is never read as 0.
' Source: record:the-engine-skeleton
Public Function EngineInputs_AddBlock(ByVal blockLabel As String, ByVal rowTotal As Long, _
                                      ByVal columnTotal As Long) As Long
    Dim cellTotal As Double
    InputsChanged
    If mBlockTotal >= BLOCK_LIMIT Then Refuse "Too many input blocks."
    If rowTotal < 1 Then Refuse "An input block needs at least one row."
    If columnTotal < 1 Then Refuse "An input block needs at least one column."
    cellTotal = CDbl(rowTotal) * CDbl(columnTotal)
    If CDbl(mCellTotal) + cellTotal > CELL_LIMIT Then Refuse "The input blocks hold too many cells."
    mBlockTotal = mBlockTotal + 1
    mLabel(mBlockTotal) = blockLabel
    mRows(mBlockTotal) = rowTotal
    mColumns(mBlockTotal) = columnTotal
    mStart(mBlockTotal) = mCellTotal
    If mCellTotal = 0 Then
        mCellTotal = CLng(cellTotal)
        ReDim mKind(1 To mCellTotal)
        ReDim mNumber(1 To mCellTotal)
        ReDim mText(1 To mCellTotal)
    Else
        mCellTotal = mCellTotal + CLng(cellTotal)
        ReDim Preserve mKind(1 To mCellTotal)
        ReDim Preserve mNumber(1 To mCellTotal)
        ReDim Preserve mText(1 To mCellTotal)
    End If
    EngineInputs_AddBlock = mBlockTotal
End Function

' Where one cell sits in the arrays. A cell outside its block is refused.
' Rule: a cell outside its block is refused, never read from the next block.
' Source: record:the-engine-skeleton
Private Function CellAt(ByVal blockIndex As Long, ByVal r As Long, ByVal c As Long) As Long
    If blockIndex < 1 Then Refuse "No such input block."
    If blockIndex > mBlockTotal Then Refuse "No such input block."
    If r < 1 Then Refuse "An input row is outside its block."
    If r > mRows(blockIndex) Then Refuse "An input row is outside its block."
    If c < 1 Then Refuse "An input cell is outside its block."
    If c > mColumns(blockIndex) Then Refuse "An input cell is outside its block."
    CellAt = mStart(blockIndex) + CLng(CDbl(r - 1) * CDbl(mColumns(blockIndex))) + c
End Function

' Put a number into one cell.
' Rule: a cell keeps the kind it was loaded with, here a number.
' Source: record:the-context-marks-each-kind-of-cell
Public Sub EngineInputs_PutNumber(ByVal blockIndex As Long, ByVal r As Long, ByVal c As Long, ByVal x As Double)
    Dim at As Long
    InputsChanged
    at = CellAt(blockIndex, r, c)
    mKind(at) = ENGINE_CELL_NUMBER
    mNumber(at) = x
End Sub

' Put a text into one cell.
' Rule: a cell keeps the kind it was loaded with, here a text.
' Source: record:the-context-marks-each-kind-of-cell
Public Sub EngineInputs_PutText(ByVal blockIndex As Long, ByVal r As Long, ByVal c As Long, ByVal content As String)
    Dim at As Long
    InputsChanged
    at = CellAt(blockIndex, r, c)
    mKind(at) = ENGINE_CELL_TEXT
    mText(at) = content
End Sub

' Put a logical value into one cell.
' Rule: a logical value is its own kind, not the number 1 or 0.
' Source: record:the-context-marks-each-kind-of-cell
Public Sub EngineInputs_PutFlag(ByVal blockIndex As Long, ByVal r As Long, ByVal c As Long, ByVal flag As Boolean)
    Dim at As Long
    InputsChanged
    at = CellAt(blockIndex, r, c)
    mKind(at) = ENGINE_CELL_FLAG
    If flag Then
        mNumber(at) = 1
    Else
        mNumber(at) = 0
    End If
End Sub

' How many blocks are loaded.
' Rule: the plan loader checks this count, because a base plan and a market plan differ in it.
' Source: record:written-rows-close-the-display-boundary
Public Function EngineInputs_BlockTotal() As Long
    EngineInputs_BlockTotal = mBlockTotal
End Function

' The label a block was added with.
' Rule: the plan loader checks this name, because the blocks come in one fixed order.
' Source: record:written-rows-close-the-display-boundary
Public Function EngineInputs_BlockLabel(ByVal blockIndex As Long) As String
    If blockIndex < 1 Then Refuse "No such input block."
    If blockIndex > mBlockTotal Then Refuse "No such input block."
    EngineInputs_BlockLabel = mLabel(blockIndex)
End Function

' The rows of a block.
' Rule: the plan loader checks a block's rows before it reads a cell.
' Source: record:written-rows-close-the-display-boundary
Public Function EngineInputs_RowTotal(ByVal blockIndex As Long) As Long
    If blockIndex < 1 Then Refuse "No such input block."
    If blockIndex > mBlockTotal Then Refuse "No such input block."
    EngineInputs_RowTotal = mRows(blockIndex)
End Function

' The columns of a block.
' Rule: the plan loader checks a block's columns before it reads a cell.
' Source: record:written-rows-close-the-display-boundary
Public Function EngineInputs_ColumnTotal(ByVal blockIndex As Long) As Long
    If blockIndex < 1 Then Refuse "No such input block."
    If blockIndex > mBlockTotal Then Refuse "No such input block."
    EngineInputs_ColumnTotal = mColumns(blockIndex)
End Function

' What one cell holds: blank, number, text or flag.
' Rule: blank, number, text and logical value are four kinds of input.
' Source: record:the-context-marks-each-kind-of-cell
Public Function EngineInputs_Kind(ByVal blockIndex As Long, ByVal r As Long, ByVal c As Long) As Long
    EngineInputs_Kind = mKind(CellAt(blockIndex, r, c))
End Function

' The number in one cell. Any other content is refused.
' Rule: a cell read as a kind it does not hold is an error, never a 0.
' Source: record:the-engine-skeleton
Public Function EngineInputs_Number(ByVal blockIndex As Long, ByVal r As Long, ByVal c As Long) As Double
    Dim at As Long
    at = CellAt(blockIndex, r, c)
    If mKind(at) <> ENGINE_CELL_NUMBER Then Refuse "An input that must be a number is not one."
    EngineInputs_Number = mNumber(at)
End Function

' The text in one cell. Any other content is refused.
' Rule: a cell read as a kind it does not hold is an error, never an empty text.
' Source: record:the-engine-skeleton
Public Function EngineInputs_Text(ByVal blockIndex As Long, ByVal r As Long, ByVal c As Long) As String
    Dim at As Long
    at = CellAt(blockIndex, r, c)
    If mKind(at) <> ENGINE_CELL_TEXT Then Refuse "An input that must be text is not text."
    EngineInputs_Text = mText(at)
End Function

' The logical value in one cell. Any other content is refused.
' Rule: a cell read as a kind it does not hold is an error, never False.
' Source: record:the-engine-skeleton
Public Function EngineInputs_Flag(ByVal blockIndex As Long, ByVal r As Long, ByVal c As Long) As Boolean
    Dim at As Long
    at = CellAt(blockIndex, r, c)
    If mKind(at) <> ENGINE_CELL_FLAG Then Refuse "An input that must be a logical value is not one."
    EngineInputs_Flag = (mNumber(at) = 1)
End Function
