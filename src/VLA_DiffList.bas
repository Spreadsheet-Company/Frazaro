Attribute VB_Name = "VLA_DiffList"
Option Explicit
Option Private Module
Public Const VLA_DIFFLIST_VERSION As String = "AXM.11"
' AXM.11, step 2: WHAT CHANGED, AS A LIST A PERSON READS. VLA_Diff.bas
' compares two workbooks and keeps rows in the door's notation; this says
' those rows as sentences and arranges them. Pure: no Excel object, no
' file, nothing raised. VLA_IDE.bas copies the lines, empties both
' stores, and only then writes the list to a sheet of a new workbook
' (EnglishIdeWhatChanged, the ribbon's "What changed?").
'
' THE THREE PARTS, in the order a list has them:
'   What was done              a sheet added, deleted, hidden or shown; a
'                              name or a Table; rows and columns inserted
'                              and deleted; every cell given a value or a
'                              formula, or cleared.
'   Errors that appeared       every changed cell that shows an error and
'                              did not before, whatever was done to it.
'   What moved because of it   a cell whose formula is the same in both
'                              workbooks and whose value is not. The
'                              comparison prints an old formula as Excel
'                              would have rewritten it for the rows and
'                              columns that moved, so two formulas that
'                              read alike are one nobody touched.
' A part with nothing in it is left out, heading and all, and the third
' is headed What moved where nothing was done.
'
' THE SENTENCES. A cell is named as Excel names one, Ledger!B2, the form
' in which the phrasebook reads every kind of change to a cell:
'   Put 35 in cell Ledger!B2.
'   Put "freight" in cell Ledger!A6.
'   Put the formula "=B6*C6" in cell Ledger!D6.
'   Clear cell Ledger!B2.
' Each is a sentence `frazaro translate-vla` reads as it stands (asked of
' the door, 2026-12-28), and so are Add a sheet called "Notes"., and
' Delete, Hide and Show sheet "Notes". A row or a column is said in the
' phrasebook's shape with the sheet added, Insert 2 rows at row 6 of sheet
' Ledger., which the door does not read: the phrasebook has no form of
' those that names a sheet. What is no instruction is said as a fact: an
' error that appeared, a value that moved, a name, a Table. A value in an
' instruction is the number as Frazaro reads one, 0.35; in a fact it is
' the cell's own showing of it, 35%, where the writer hands one over
' (DiffListWent, which keeps nothing, so a writer asks it after the list
' is let go).
'
' WHAT IS FOLDED. A line's level is 0, or 1 for a line that stands under
' the line above it: the cells of rows or columns inserted, under the line
' that says so; FOLD_FROM or more like edits one under the other down a
' column, under one line that says them once; and every line of the third
' part, under its note.
'
' HOW MUCH IS LISTED. A part keeps the lines it is given up to the most
' its builder names and counts the rest, which its last line says.
'
' WHAT A CELL CAN REACH (SEC.35). Every entry here is a Sub, which no
' formula calls, and the lines are kept only between DiffListBuild and
' DiffListEmpty, which the writer calls before it writes its first cell
' and again on every way out.

' The parts of a list.
Public Const LIST_DONE As Long = 1
Public Const LIST_ERRORS As Long = 2
Public Const LIST_MOVED As Long = 3

' What a line is.
Public Const LINE_HEADING As Long = 1         ' a part's heading
Public Const LINE_CHANGE As Long = 2          ' one change
Public Const LINE_GROUP As Long = 3           ' the lines under it, said once
Public Const LINE_NOTE As Long = 4            ' words about the list itself

' Which workbook a line's place is in.
Public Const LIST_NO_PLACE As Long = -1
Public Const LIST_IN_OLDER As Long = 0
Public Const LIST_IN_NEWER As Long = 1

' Like edits one under the other are said once from this many.
Private Const FOLD_FROM As Long = 4
' The longest text and the longest formula a sentence quotes, and the most
' places a numeral is written out to.
Private Const QUOTE_MOST As Long = 60
Private Const FORMULA_MOST As Long = 120
Private Const PLAIN_MOST As Long = 20

' How a line's words are made: kept as they were written, or made when
' they are read, since a fact says a value as its cell shows it.
Private Const SAID_KEPT As Long = 0
Private Const SAID_WENT As Long = 1

' The lines, in the order they were made.
Private mWhat() As Long
Private mPart() As Long
Private mLevel() As Long
Private mSaid() As Long
Private mWords() As String
Private mCellName() As String
Private mSheet() As String
Private mPlace() As String
Private mLinkTo() As String
Private mSide() As Long
Private mRowAt() As Long
Private mColAt() As Long
Private mOldKind() As Long
Private mOldText() As String
Private mOldFormula() As String
Private mNewKind() As Long
Private mNewText() As String
Private mNewFormula() As String
Private mLines As Long

' The lines in the order a list has them, part by part.
Private mOrder() As Long
Private mOrdered As Long

' A part's changes: how many it was told, how many lines it kept, how many
' changes it kept no line of.
Private mTold() As Long
Private mKept() As Long
Private mUnlisted() As Long
Private mMost As Long

' What the comparison counted, as it said it, and whether the lines'
' arrays have been made yet.
Private mTally As String
Private mReady As Boolean

' ---------------------------------------------------------------------
'  The list made and let go
' ---------------------------------------------------------------------

' Lets every line go.
Public Sub DiffListEmpty()
    mReady = True
    mLines = 0
    ReDim mWhat(1 To 64)
    ReDim mPart(1 To 64)
    ReDim mLevel(1 To 64)
    ReDim mSaid(1 To 64)
    ReDim mWords(1 To 64)
    ReDim mCellName(1 To 64)
    ReDim mSheet(1 To 64)
    ReDim mPlace(1 To 64)
    ReDim mLinkTo(1 To 64)
    ReDim mSide(1 To 64)
    ReDim mRowAt(1 To 64)
    ReDim mColAt(1 To 64)
    ReDim mOldKind(1 To 64)
    ReDim mOldText(1 To 64)
    ReDim mOldFormula(1 To 64)
    ReDim mNewKind(1 To 64)
    ReDim mNewText(1 To 64)
    ReDim mNewFormula(1 To 64)
    mOrdered = 0
    ReDim mOrder(1 To 8)
    ReDim mTold(1 To 3)
    ReDim mKept(1 To 3)
    ReDim mUnlisted(1 To 3)
    mMost = 0
    mTally = ""
End Sub

' Says the rows VLA_Diff keeps of its last run as a list, each part
' keeping at most `most` lines; how many lines the list has comes back.
' The comparison's rows are read and left as they are.
Public Sub DiffListBuild(ByVal most As Long, ByRef lineCount As Long)
    Dim n As Long, i As Long, j As Long, rowKind As Long
    Dim sheetName As String, cellName As String
    DiffListEmpty
    mMost = most
    If mMost < 1 Then mMost = 1
    mTally = VLA_Diff.DiffTally()
    n = VLA_Diff.DiffRows()
    i = 1
    Do While i <= n
        rowKind = VLA_Diff.DiffRowKind(i)
        If rowKind = VLA_Diff.DIFF_SHEET_REMOVED Or rowKind = VLA_Diff.DIFF_SHEET_ADDED _
           Or rowKind = VLA_Diff.DIFF_SHEET_CHANGED Then
            TellSheet i
            i = i + 1
        ElseIf Not PlaceOfRow(i, sheetName, cellName) Then
            TellName i
            i = i + 1
        Else
            j = BlockEnd(i, n, sheetName)
            TellBlock i, j, sheetName
            i = j + 1
        End If
    Loop
    Arrange
    lineCount = mOrdered
End Sub

' ---------------------------------------------------------------------
'  The list read back
' ---------------------------------------------------------------------

' How many changes each part was told, kept as lines or not, and how many
' cells the comparison compared.
Public Sub DiffListCounts(ByRef doneCount As Long, ByRef errorCount As Long, ByRef movedCount As Long, _
                          ByRef comparedCount As Long)
    doneCount = 0
    errorCount = 0
    movedCount = 0
    comparedCount = 0
    If Not mReady Then Exit Sub
    doneCount = mTold(LIST_DONE)
    errorCount = mTold(LIST_ERRORS)
    movedCount = mTold(LIST_MOVED)
    comparedCount = TallyNumber("compared")
End Sub

' What changed, counted in one line: 2 rows inserted, 1 row deleted, and
' 14 cells changed. 54 cells were compared.
Public Sub DiffListSummary(ByRef words As String)
    Dim items() As String
    Dim n As Long, compared As Long
    words = ""
    If Len(mTally) = 0 Then Exit Sub
    ReDim items(1 To 10)
    AddCounted items, n, TallyNumber("sheets-added"), "sheet", "added"
    AddCounted items, n, TallyNumber("sheets-removed"), "sheet", "deleted"
    AddCounted items, n, TallyNumber("sheets-changed"), "sheet", "hidden or shown"
    AddCounted items, n, TallyNumber("names"), "name", "changed"
    AddCounted items, n, TallyNumber("tables"), "Table", "changed"
    AddCounted items, n, TallyNumber("rows-added"), "row", "inserted"
    AddCounted items, n, TallyNumber("rows-removed"), "row", "deleted"
    AddCounted items, n, TallyNumber("columns-added"), "column", "inserted"
    AddCounted items, n, TallyNumber("columns-removed"), "column", "deleted"
    AddCounted items, n, TallyNumber("cells"), "cell", "changed"
    If n = 0 Then
        words = "Nothing changed."
    Else
        words = AndList(items, n) & "."
    End If
    compared = TallyNumber("compared")
    If compared = 1 Then
        words = words & " 1 cell was compared."
    Else
        words = words & " " & CStr(compared) & " cells were compared."
    End If
End Sub

' One line of the list, the first line 1: what it is, its part, its level
' and its words. what is 0 where there is no such line.
Public Sub DiffListLine(ByVal i As Long, ByRef what As Long, ByRef part As Long, ByRef level As Long, _
                        ByRef words As String)
    Dim k As Long
    what = 0
    part = 0
    level = 0
    words = ""
    If Not mReady Then Exit Sub
    If i < 1 Or i > mOrdered Then Exit Sub
    k = mOrder(i)
    what = mWhat(k)
    part = mPart(k)
    level = mLevel(k)
    If mSaid(k) = SAID_WENT Then
        words = WentWords(mCellName(k), mOldKind(k), mOldText(k), "", mNewKind(k), mNewText(k), "")
    Else
        words = mWords(k)
    End If
End Sub

' Where a line's change is: its sheet, its place as a list shows it (B14,
' 6:7 for rows, C:C for a column), which workbook that place is in, and
' the place a link goes to. rowAt and colAt are a changed cell's, 0 for
' any other line. side is LIST_NO_PLACE where the line has no place.
Public Sub DiffListPlace(ByVal i As Long, ByRef sheetName As String, ByRef place As String, _
                         ByRef side As Long, ByRef linkTo As String, ByRef rowAt As Long, ByRef colAt As Long)
    Dim k As Long
    sheetName = ""
    place = ""
    side = LIST_NO_PLACE
    linkTo = ""
    rowAt = 0
    colAt = 0
    If Not mReady Then Exit Sub
    If i < 1 Or i > mOrdered Then Exit Sub
    k = mOrder(i)
    sheetName = mSheet(k)
    place = mPlace(k)
    side = mSide(k)
    linkTo = mLinkTo(k)
    rowAt = mRowAt(k)
    colAt = mColAt(k)
End Sub

' What a line's change held before and holds now: each side's kind, one
' of VLA_Diff's DIFF_ kinds of value, its text, and its formula from the
' = on, or empty.
Public Sub DiffListSides(ByVal i As Long, ByRef oldKind As Long, ByRef oldText As String, _
                         ByRef oldFormula As String, ByRef newKind As Long, ByRef newText As String, _
                         ByRef newFormula As String)
    Dim k As Long
    oldKind = VLA_Diff.DIFF_NONE
    oldText = ""
    oldFormula = ""
    newKind = VLA_Diff.DIFF_NONE
    newText = ""
    newFormula = ""
    If Not mReady Then Exit Sub
    If i < 1 Or i > mOrdered Then Exit Sub
    k = mOrder(i)
    oldKind = mOldKind(k)
    oldText = mOldText(k)
    oldFormula = mOldFormula(k)
    newKind = mNewKind(k)
    newText = mNewText(k)
    newFormula = mNewFormula(k)
End Sub

' The cell a fact is about, as the fact names it, Ledger!D14: a fact is a
' line that says a value went from one to another. Empty where line i is
' no fact.
Public Sub DiffListFact(ByVal i As Long, ByRef cellName As String)
    Dim k As Long
    cellName = ""
    If Not mReady Then Exit Sub
    If i < 1 Or i > mOrdered Then Exit Sub
    k = mOrder(i)
    If mSaid(k) = SAID_WENT Then cellName = mCellName(k)
End Sub

' A fact's words where its cell shows a number in words of its own, 35%
' or 12/28/2026, which are said in place of the numeral. A side that is
' no number keeps its own words, and so does one handed nothing. Keeps
' nothing and reads nothing kept, so a writer asks it after the list is
' let go.
Public Sub DiffListWent(ByVal cellName As String, ByVal oldKind As Long, ByVal oldText As String, _
                        ByVal oldShown As String, ByVal newKind As Long, ByVal newText As String, _
                        ByVal newShown As String, ByRef words As String)
    words = WentWords(cellName, oldKind, oldText, oldShown, newKind, newText, newShown)
End Sub

' A numeral of a row as the number it spells. fits is False, and held 0,
' where it spells none a cell can hold: the list then shows the numeral
' as the text it is. Keeps nothing.
Public Sub DiffListNumber(ByVal numeral As String, ByRef held As Double, ByRef fits As Boolean)
    Dim e As Long, dot As Long, wholeDigits As Long, expo As Long
    Dim mantissa As String, expoText As String
    held = 0#
    fits = False
    If Len(numeral) = 0 Then Exit Sub
    e = InStr(1, numeral, "E", vbBinaryCompare)
    If e = 0 Then
        mantissa = numeral
    Else
        mantissa = Left$(numeral, e - 1)
        expoText = Mid$(numeral, e + 1)
        If Left$(expoText, 1) = "+" Or Left$(expoText, 1) = "-" Then
            If Not AllDigits(Mid$(expoText, 2)) Then Exit Sub
        ElseIf Not AllDigits(expoText) Then
            Exit Sub
        End If
        If Len(expoText) > 5 Then Exit Sub
        expo = CLng(expoText)
    End If
    If Left$(mantissa, 1) = "-" Then mantissa = Mid$(mantissa, 2)
    dot = InStr(1, mantissa, ".", vbBinaryCompare)
    If dot = 0 Then
        If Not AllDigits(mantissa) Then Exit Sub
        wholeDigits = Len(mantissa)
    Else
        If Not AllDigits(Left$(mantissa, dot - 1) & Mid$(mantissa, dot + 1)) Then Exit Sub
        wholeDigits = dot - 1
    End If
    ' No cell holds a number from 1E+308 on, and Val stops on a numeral
    ' past the last Double.
    If wholeDigits + expo > 308 Then Exit Sub
    held = Val(numeral)
    fits = True
End Sub

' ---------------------------------------------------------------------
'  A row's sheet, and the rows about one sheet
' ---------------------------------------------------------------------

' The sheet a row is about, and for a changed cell its address; False for
' a row about no sheet's rows, columns or cells: a sheet's own row, a
' name's, a Table's.
Private Function PlaceOfRow(ByVal i As Long, ByRef sheetName As String, ByRef cellName As String) As Boolean
    Dim key As String
    Dim bang As Long
    sheetName = ""
    cellName = ""
    Select Case VLA_Diff.DiffRowKind(i)
    Case VLA_Diff.DIFF_ROW_REMOVED, VLA_Diff.DIFF_ROW_ADDED
        sheetName = VLA_Diff.DiffRowKey(i)
        PlaceOfRow = True
    Case VLA_Diff.DIFF_COLUMN_REMOVED, VLA_Diff.DIFF_COLUMN_ADDED
        sheetName = VLA_Diff.DiffRowKey(i)
        PlaceOfRow = True
    Case VLA_Diff.DIFF_CHANGED
        If VLA_Diff.DiffRowAtRow(i) = 0 Then Exit Function
        key = VLA_Diff.DiffRowKey(i)
        bang = InStrRev(key, "!")
        If bang = 0 Then Exit Function
        sheetName = Left$(key, bang - 1)
        cellName = Mid$(key, bang + 1)
        If Len(sheetName) >= 2 Then
            If Left$(sheetName, 1) = "'" And Right$(sheetName, 1) = "'" Then
                sheetName = Replace(Mid$(sheetName, 2, Len(sheetName) - 2), "''", "'")
            End If
        End If
        PlaceOfRow = True
    End Select
End Function

' The last row of the run of rows about one sheet that begins at first.
Private Function BlockEnd(ByVal first As Long, ByVal n As Long, ByVal sheetName As String) As Long
    Dim j As Long
    Dim nextSheet As String, nextCell As String
    j = first
    Do While j < n
        If Not PlaceOfRow(j + 1, nextSheet, nextCell) Then Exit Do
        If nextSheet <> sheetName Then Exit Do
        j = j + 1
    Loop
    BlockEnd = j
End Function

' ---------------------------------------------------------------------
'  One sheet's rows told
' ---------------------------------------------------------------------

' The rows about one sheet: its rows and columns deleted and inserted,
' the cells of an inserted row or column under the line that says it,
' then every other changed cell.
Private Sub TellBlock(ByVal first As Long, ByVal last As Long, ByVal sheetName As String)
    Dim outRows() As Long, inRows() As Long, outCols() As Long, inCols() As Long
    Dim held() As Long, heldRun() As Long, nextOf() As Long
    Dim runFirst() As Long, runLast() As Long, runHead() As Long, runTail() As Long
    Dim nOutRows As Long, nInRows As Long, nOutCols As Long, nInCols As Long
    Dim nHeld As Long, runs As Long, rowRuns As Long
    Dim n As Long, i As Long, k As Long, h As Long, r As Long
    Dim rowRun As Object, colRun As Object
    Dim startsRun As Boolean
    Dim rowKey As String, colKey As String

    n = last - first + 1
    ReDim outRows(1 To n)
    ReDim inRows(1 To n)
    ReDim outCols(1 To n)
    ReDim inCols(1 To n)
    ReDim held(1 To n)
    For i = first To last
        Select Case VLA_Diff.DiffRowKind(i)
        Case VLA_Diff.DIFF_ROW_REMOVED
            nOutRows = nOutRows + 1
            outRows(nOutRows) = VLA_Diff.DiffRowAtRow(i)
        Case VLA_Diff.DIFF_ROW_ADDED
            nInRows = nInRows + 1
            inRows(nInRows) = VLA_Diff.DiffRowAtRow(i)
        Case VLA_Diff.DIFF_COLUMN_REMOVED
            nOutCols = nOutCols + 1
            outCols(nOutCols) = VLA_Diff.DiffRowAtColumn(i)
        Case VLA_Diff.DIFF_COLUMN_ADDED
            nInCols = nInCols + 1
            inCols(nInCols) = VLA_Diff.DiffRowAtColumn(i)
        Case Else
            nHeld = nHeld + 1
            held(nHeld) = i
        End Select
    Next i

    ' The runs of rows inserted, then of columns: rows 6 and 7 are one
    ' run, said once.
    Set rowRun = CreateObject("Scripting.Dictionary")
    Set colRun = CreateObject("Scripting.Dictionary")
    ReDim runFirst(1 To nInRows + nInCols + 1)
    ReDim runLast(1 To nInRows + nInCols + 1)
    ReDim runHead(1 To nInRows + nInCols + 1)
    ReDim runTail(1 To nInRows + nInCols + 1)
    For k = 1 To nInRows
        startsRun = (k = 1)
        If Not startsRun Then startsRun = (inRows(k) <> inRows(k - 1) + 1)
        If startsRun Then
            runs = runs + 1
            runFirst(runs) = inRows(k)
        End If
        runLast(runs) = inRows(k)
        rowRun(CStr(inRows(k))) = runs
    Next k
    rowRuns = runs
    For k = 1 To nInCols
        startsRun = (k = 1)
        If Not startsRun Then startsRun = (inCols(k) <> inCols(k - 1) + 1)
        If startsRun Then
            runs = runs + 1
            runFirst(runs) = inCols(k)
        End If
        runLast(runs) = inCols(k)
        colRun(CStr(inCols(k))) = runs
    Next k

    ' Each cell to the run it stands in, a row's before a column's, or to
    ' none; a run's cells stay in the order they came.
    ReDim heldRun(1 To n)
    ReDim nextOf(1 To n)
    For h = 1 To nHeld
        rowKey = CStr(VLA_Diff.DiffRowAtRow(held(h)))
        colKey = CStr(VLA_Diff.DiffRowAtColumn(held(h)))
        r = 0
        If rowRun.Exists(rowKey) Then
            r = rowRun(rowKey)
        ElseIf colRun.Exists(colKey) Then
            r = colRun(colKey)
        End If
        heldRun(h) = r
        If r > 0 Then
            If runHead(r) = 0 Then
                runHead(r) = h
            Else
                nextOf(runTail(r)) = h
            End If
            runTail(r) = h
        End If
    Next h

    TellTakenOut sheetName, outRows, nOutRows, True
    For r = 1 To rowRuns
        TellSpan sheetName, runFirst(r), runLast(r), True, True
        h = runHead(r)
        Do While h > 0
            TellUnder held(h), sheetName
            h = nextOf(h)
        Loop
    Next r
    TellTakenOut sheetName, outCols, nOutCols, False
    For r = rowRuns + 1 To runs
        TellSpan sheetName, runFirst(r), runLast(r), False, True
        h = runHead(r)
        Do While h > 0
            TellUnder held(h), sheetName
            h = nextOf(h)
        Loop
    Next r
    TellEdits sheetName, held, heldRun, nHeld
End Sub

' The rows or the columns deleted, those one after the other said once.
Private Sub TellTakenOut(ByVal sheetName As String, ByRef places() As Long, ByVal n As Long, _
                         ByVal areRows As Boolean)
    Dim k As Long, a As Long, b As Long
    k = 1
    Do While k <= n
        a = places(k)
        b = a
        Do While k < n
            If places(k + 1) <> b + 1 Then Exit Do
            k = k + 1
            b = places(k)
        Loop
        TellSpan sheetName, a, b, areRows, False
        k = k + 1
    Loop
End Sub

' Rows a to b, or columns, inserted or deleted, as one line.
Private Sub TellSpan(ByVal sheetName As String, ByVal a As Long, ByVal b As Long, _
                     ByVal areRows As Boolean, ByVal putIn As Boolean)
    Dim n As Long, k As Long
    Dim words As String, ofSheet As String, fromName As String, toName As String
    n = b - a + 1
    ofSheet = " of sheet " & SheetWords(sheetName) & "."
    If areRows Then
        fromName = CStr(a)
        toName = CStr(b)
        If putIn Then
            If n = 1 Then
                words = "Insert a row above row " & fromName & ofSheet
            Else
                words = "Insert " & CStr(n) & " rows at row " & fromName & ofSheet
            End If
        ElseIf n = 1 Then
            words = "Delete row " & fromName & ofSheet & " That is its number in the older version."
        Else
            words = "Delete rows " & fromName & " through " & toName & ofSheet & _
                    " Those are their numbers in the older version."
        End If
    Else
        fromName = VLA_Refers.RefersColumnLetters(a)
        toName = VLA_Refers.RefersColumnLetters(b)
        If putIn Then
            If n = 1 Then
                words = "Insert a column before column " & fromName & ofSheet
            Else
                words = "Insert " & CStr(n) & " columns before column " & fromName & ofSheet
            End If
        ElseIf n = 1 Then
            words = "Delete column " & fromName & ofSheet & " That is its letter in the older version."
        Else
            words = "Delete columns " & fromName & " through " & toName & ofSheet & _
                    " Those are their letters in the older version."
        End If
    End If
    k = NewLine(LINE_CHANGE, LIST_DONE, 0, words)
    CountTold LIST_DONE, n, k
    If k = 0 Then Exit Sub
    mSheet(k) = sheetName
    mPlace(k) = fromName & ":" & toName
    mLinkTo(k) = mPlace(k)
    If putIn Then mSide(k) = LIST_IN_NEWER Else mSide(k) = LIST_IN_OLDER
End Sub

' A cell of a row or a column inserted: under the line that says so,
' unless it shows an error, which is never folded away.
Private Sub TellUnder(ByVal i As Long, ByVal sheetName As String)
    Dim part As Long
    Dim likeness As String
    PartOfRow i, part, likeness
    If part = LIST_DONE Then
        TellCell i, sheetName, LIST_DONE, 1
    Else
        TellCell i, sheetName, part, LevelOf(part)
    End If
End Sub

' The changed cells that stand in no inserted row or column. An error
' that appeared and a value that moved go to their parts as they come;
' the edits are told in their order, FOLD_FROM or more alike one under
' the other down a column said once with the cells under that line.
Private Sub TellEdits(ByVal sheetName As String, ByRef held() As Long, ByRef heldRun() As Long, _
                      ByVal nHeld As Long)
    Dim edit() As Long, rowOf() As Long, colOf() As Long
    Dim foldOf() As Long, nextIn() As Long, foldLen() As Long, foldFirst() As Long
    Dim likeOf() As String
    Dim lastInCol As Object
    Dim nEdits As Long, folds As Long, h As Long, e As Long, p As Long, part As Long, f As Long
    Dim likeness As String, colKey As String
    Dim joins As Boolean

    If nHeld = 0 Then Exit Sub
    ReDim edit(1 To nHeld)
    ReDim rowOf(1 To nHeld)
    ReDim colOf(1 To nHeld)
    ReDim foldOf(1 To nHeld)
    ReDim nextIn(1 To nHeld)
    ReDim foldLen(1 To nHeld)
    ReDim foldFirst(1 To nHeld)
    ReDim likeOf(1 To nHeld)
    Set lastInCol = CreateObject("Scripting.Dictionary")
    For h = 1 To nHeld
        If heldRun(h) = 0 Then
            PartOfRow held(h), part, likeness
            If part <> LIST_DONE Then
                TellCell held(h), sheetName, part, LevelOf(part)
            Else
                nEdits = nEdits + 1
                e = nEdits
                edit(e) = held(h)
                rowOf(e) = VLA_Diff.DiffRowAtRow(held(h))
                colOf(e) = VLA_Diff.DiffRowAtColumn(held(h))
                likeOf(e) = likeness
                colKey = CStr(colOf(e))
                joins = False
                If lastInCol.Exists(colKey) Then
                    p = lastInCol(colKey)
                    If rowOf(p) = rowOf(e) - 1 Then joins = (likeOf(p) = likeOf(e))
                End If
                If joins Then
                    foldOf(e) = foldOf(p)
                    nextIn(p) = e
                    foldLen(foldOf(e)) = foldLen(foldOf(e)) + 1
                Else
                    folds = folds + 1
                    foldOf(e) = folds
                    foldFirst(folds) = e
                    foldLen(folds) = 1
                End If
                lastInCol(colKey) = e
            End If
        End If
    Next h

    For e = 1 To nEdits
        f = foldOf(e)
        If foldLen(f) < FOLD_FROM Then
            TellCell edit(e), sheetName, LIST_DONE, 0
        ElseIf foldFirst(f) = e Then
            TellFold edit(e), sheetName, likeOf(e), colOf(e), rowOf(e), foldLen(f)
            p = e
            Do While p > 0
                TellCell edit(p), sheetName, LIST_DONE, 1
                p = nextIn(p)
            Loop
        End If
    Next e
End Sub

' The line that says a column of like edits once. i is the first of them.
Private Sub TellFold(ByVal i As Long, ByVal sheetName As String, ByVal likeness As String, _
                     ByVal colAt As Long, ByVal firstRow As Long, ByVal cellCount As Long)
    Dim k As Long, newKind As Long
    Dim letters As String, place As String, words As String
    Dim newText As String, newFormula As String
    letters = VLA_Refers.RefersColumnLetters(colAt)
    place = letters & CStr(firstRow) & ":" & letters & CStr(firstRow + cellCount - 1)
    words = CStr(cellCount) & " cells in a column were "
    If likeness = "c" Then
        words = words & "cleared"
    ElseIf likeness = "v" Then
        words = words & "given values"
    Else
        ParseSide VLA_Diff.DiffRowNew(i), newFormula, newKind, newText
        If Len(newFormula) <= FORMULA_MOST Then
            words = words & "given formulas like " & Quoted(newFormula)
        Else
            words = words & "given formulas that read alike"
        End If
    End If
    words = words & ": " & VLA_Refers.RefersQuoteSheet(sheetName) & "!" & place & "."
    k = NewLine(LINE_GROUP, LIST_DONE, 0, words)
    If k = 0 Then Exit Sub
    mSheet(k) = sheetName
    mPlace(k) = place
    mLinkTo(k) = place
    mSide(k) = LIST_IN_NEWER
End Sub

' ---------------------------------------------------------------------
'  One row told
' ---------------------------------------------------------------------

' Where a changed cell is told: its part, and for an edit what a column
' of like edits has alike - c a cell cleared, v a value put in, f and the
' formula less its references a formula put in.
Private Sub PartOfRow(ByVal i As Long, ByRef part As Long, ByRef likeness As String)
    Dim oldKind As Long, newKind As Long
    Dim oldText As String, newText As String, oldFormula As String, newFormula As String
    ParseSide VLA_Diff.DiffRowOld(i), oldFormula, oldKind, oldText
    ParseSide VLA_Diff.DiffRowNew(i), newFormula, newKind, newText
    likeness = ""
    If newKind = VLA_Diff.DIFF_ERROR And oldKind <> VLA_Diff.DIFF_ERROR Then
        part = LIST_ERRORS
    ElseIf Len(newFormula) > 0 And newFormula = oldFormula Then
        part = LIST_MOVED
    Else
        part = LIST_DONE
        If Len(newFormula) > 0 Then
            likeness = "f" & VLA_Align.AlignSkeleton(newFormula)
        ElseIf newKind = VLA_Diff.DIFF_NONE Then
            likeness = "c"
        Else
            likeness = "v"
        End If
    End If
End Sub

' The level a part's own lines stand at: the third part's are folded.
Private Function LevelOf(ByVal part As Long) As Long
    If part = LIST_MOVED Then LevelOf = 1
End Function

' A fact: a cell's value went from one to another.
Private Function WentWords(ByVal cellName As String, ByVal oldKind As Long, ByVal oldText As String, _
                           ByVal oldShown As String, ByVal newKind As Long, ByVal newText As String, _
                           ByVal newShown As String) As String
    WentWords = "Cell " & cellName & " went from " & ValueWords(oldKind, oldText, oldShown) & _
                " to " & ValueWords(newKind, newText, newShown) & "."
End Function

' One changed cell as its line.
Private Sub TellCell(ByVal i As Long, ByVal sheetName As String, ByVal part As Long, ByVal level As Long)
    Dim oldKind As Long, newKind As Long, k As Long, said As Long
    Dim oldText As String, newText As String, oldFormula As String, newFormula As String
    Dim cellName As String, words As String
    cellName = VLA_Diff.DiffRowKey(i)
    ParseSide VLA_Diff.DiffRowOld(i), oldFormula, oldKind, oldText
    ParseSide VLA_Diff.DiffRowNew(i), newFormula, newKind, newText
    said = SAID_KEPT
    Select Case part
    Case LIST_ERRORS
        words = "Cell " & cellName & " now shows " & newText & "."
        If Len(newFormula) > 0 Then
            If Len(oldFormula) = 0 Then
                words = words & " Its formula is new."
            ElseIf newFormula = oldFormula Then
                words = words & " Its formula did not change."
            ElseIf CountOf(newFormula, "#REF!") > CountOf(oldFormula, "#REF!") Then
                words = words & " Its formula lost what it referred to."
            Else
                words = words & " Its formula changed."
            End If
        End If
    Case LIST_MOVED
        said = SAID_WENT
    Case Else
        If Len(newFormula) > 0 Then
            words = "Put " & FormulaWords(newFormula) & " in cell " & cellName & "."
        ElseIf newKind = VLA_Diff.DIFF_NONE Then
            words = "Clear cell " & cellName & "."
        ElseIf newKind = VLA_Diff.DIFF_ERROR Then
            words = "Cell " & cellName & " now holds " & newText & "."
        Else
            words = "Put " & ValueWords(newKind, newText, "") & " in cell " & cellName & "."
        End If
    End Select
    k = NewLine(LINE_CHANGE, part, level, words)
    CountTold part, 1, k
    If k = 0 Then Exit Sub
    mSaid(k) = said
    mCellName(k) = cellName
    mSheet(k) = sheetName
    mPlace(k) = Mid$(cellName, InStrRev(cellName, "!") + 1)
    mLinkTo(k) = mPlace(k)
    mSide(k) = LIST_IN_NEWER
    mRowAt(k) = VLA_Diff.DiffRowAtRow(i)
    mColAt(k) = VLA_Diff.DiffRowAtColumn(i)
    mOldKind(k) = oldKind
    mOldText(k) = oldText
    mOldFormula(k) = oldFormula
    mNewKind(k) = newKind
    mNewText(k) = newText
    mNewFormula(k) = newFormula
End Sub

' A sheet added, deleted, hidden or shown.
Private Sub TellSheet(ByVal i As Long)
    Dim rowKind As Long, k As Long, side As Long
    Dim sheetName As String, was As String, isNow As String, words As String
    rowKind = VLA_Diff.DiffRowKind(i)
    sheetName = VLA_Diff.DiffRowKey(i)
    was = VLA_Diff.DiffRowOld(i)
    isNow = VLA_Diff.DiffRowNew(i)
    side = LIST_IN_NEWER
    If rowKind = VLA_Diff.DIFF_SHEET_ADDED Then
        words = "Add a sheet called " & Quoted(sheetName) & "."
        If isNow <> "visible" Then words = words & " It is " & StateWords(isNow) & "."
    ElseIf rowKind = VLA_Diff.DIFF_SHEET_REMOVED Then
        words = "Delete sheet " & Quoted(sheetName) & "."
        side = LIST_IN_OLDER
    ElseIf was = "visible" And isNow = "hidden" Then
        words = "Hide sheet " & Quoted(sheetName) & "."
    ElseIf was = "hidden" And isNow = "visible" Then
        words = "Show sheet " & Quoted(sheetName) & "."
    Else
        words = "Sheet " & Quoted(sheetName) & " went from " & StateWords(was) & " to " & _
                StateWords(isNow) & "."
    End If
    k = NewLine(LINE_CHANGE, LIST_DONE, 0, words)
    CountTold LIST_DONE, 1, k
    If k = 0 Then Exit Sub
    mSheet(k) = sheetName
    mSide(k) = side
    mLinkTo(k) = "A1"
    If rowKind <> VLA_Diff.DIFF_SHEET_ADDED Then
        mOldKind(k) = VLA_Diff.DIFF_TEXT
        mOldText(k) = StateWords(was)
    End If
    If rowKind <> VLA_Diff.DIFF_SHEET_REMOVED Then
        mNewKind(k) = VLA_Diff.DIFF_TEXT
        mNewText(k) = StateWords(isNow)
    End If
End Sub

' A sheet's state in words.
Private Function StateWords(ByVal stateWord As String) As String
    If stateWord = "very-hidden" Then
        StateWords = "very hidden"
    Else
        StateWords = stateWord
    End If
End Function

' A name or a Table that is new, gone, or refers to another place.
Private Sub TellName(ByVal i As Long)
    Dim oldKind As Long, newKind As Long, k As Long
    Dim oldText As String, newText As String, oldFormula As String, newFormula As String
    Dim key As String, words As String
    key = VLA_Diff.DiffRowKey(i)
    ParseSide VLA_Diff.DiffRowOld(i), oldFormula, oldKind, oldText
    ParseSide VLA_Diff.DiffRowNew(i), newFormula, newKind, newText
    If VLA_Diff.DiffRowIsTable(i) Then
        If oldKind = VLA_Diff.DIFF_NONE Then
            words = "The Table " & key & " is new. It covers " & RefersWords(newText) & "."
        ElseIf newKind = VLA_Diff.DIFF_NONE Then
            words = "The Table " & key & " is gone. It covered " & RefersWords(oldText) & "."
        Else
            words = "The Table " & key & " now covers " & RefersWords(newText) & ". It covered " & _
                    RefersWords(oldText) & "."
        End If
    ElseIf oldKind = VLA_Diff.DIFF_NONE Then
        words = "The name " & key & " is new. It refers to " & RefersWords(newText) & "."
    ElseIf newKind = VLA_Diff.DIFF_NONE Then
        words = "The name " & key & " is gone. It referred to " & RefersWords(oldText) & "."
    Else
        words = "The name " & key & " now refers to " & RefersWords(newText) & ". It referred to " & _
                RefersWords(oldText) & "."
    End If
    k = NewLine(LINE_CHANGE, LIST_DONE, 0, words)
    CountTold LIST_DONE, 1, k
    If k = 0 Then Exit Sub
    mOldKind(k) = oldKind
    mOldText(k) = oldText
    mNewKind(k) = newKind
    mNewText(k) = newText
End Sub

' ---------------------------------------------------------------------
'  The lines kept and put in order
' ---------------------------------------------------------------------

' One more line, its place and its sides empty; its number comes back. A
' change's line or a group's comes back 0, and nothing is kept, once its
' part holds its most.
Private Function NewLine(ByVal what As Long, ByVal part As Long, ByVal level As Long, _
                         ByVal words As String) As Long
    Dim room As Long
    If what = LINE_CHANGE Or what = LINE_GROUP Then
        If mKept(part) >= mMost Then Exit Function
        mKept(part) = mKept(part) + 1
    End If
    mLines = mLines + 1
    If mLines > UBound(mWhat) Then
        room = mLines * 2
        ReDim Preserve mWhat(1 To room)
        ReDim Preserve mPart(1 To room)
        ReDim Preserve mLevel(1 To room)
        ReDim Preserve mSaid(1 To room)
        ReDim Preserve mWords(1 To room)
        ReDim Preserve mCellName(1 To room)
        ReDim Preserve mSheet(1 To room)
        ReDim Preserve mPlace(1 To room)
        ReDim Preserve mLinkTo(1 To room)
        ReDim Preserve mSide(1 To room)
        ReDim Preserve mRowAt(1 To room)
        ReDim Preserve mColAt(1 To room)
        ReDim Preserve mOldKind(1 To room)
        ReDim Preserve mOldText(1 To room)
        ReDim Preserve mOldFormula(1 To room)
        ReDim Preserve mNewKind(1 To room)
        ReDim Preserve mNewText(1 To room)
        ReDim Preserve mNewFormula(1 To room)
    End If
    mWhat(mLines) = what
    mPart(mLines) = part
    mLevel(mLines) = level
    mSaid(mLines) = SAID_KEPT
    mWords(mLines) = words
    mCellName(mLines) = ""
    mSheet(mLines) = ""
    mPlace(mLines) = ""
    mLinkTo(mLines) = ""
    mSide(mLines) = LIST_NO_PLACE
    mRowAt(mLines) = 0
    mColAt(mLines) = 0
    mOldKind(mLines) = VLA_Diff.DIFF_NONE
    mOldText(mLines) = ""
    mOldFormula(mLines) = ""
    mNewKind(mLines) = VLA_Diff.DIFF_NONE
    mNewText(mLines) = ""
    mNewFormula(mLines) = ""
    NewLine = mLines
End Function

' n changes told in a part, kept as line k or, where k is 0, as none.
Private Sub CountTold(ByVal part As Long, ByVal n As Long, ByVal k As Long)
    mTold(part) = mTold(part) + n
    If k = 0 Then mUnlisted(part) = mUnlisted(part) + n
End Sub

' The list's order: each part that was told anything under its heading,
' the third under its note too, and a part that kept no line of some of
' its changes ending on the line that says how many.
Private Sub Arrange()
    Dim part As Long, k As Long, made As Long
    Dim words As String
    made = mLines
    ReDim mOrder(1 To made + 8)
    mOrdered = 0
    For part = LIST_DONE To LIST_MOVED
        If mTold(part) > 0 Then
            If part = LIST_DONE Then
                words = "What was done"
            ElseIf part = LIST_ERRORS Then
                words = "Errors that appeared"
            ElseIf mTold(LIST_DONE) > 0 Then
                words = "What moved because of it"
            Else
                words = "What moved"
            End If
            PutInOrder NewLine(LINE_HEADING, part, 0, words & " (" & CStr(mTold(part)) & ")")
            If part = LIST_MOVED Then
                PutInOrder NewLine(LINE_NOTE, part, 0, "These formulas are the same in both versions, " & _
                           "and only their values moved. A formula that reads the date, a random number, " & _
                           "or another workbook moves by itself.")
            End If
            For k = 1 To made
                If mPart(k) = part Then PutInOrder k
            Next k
            If mUnlisted(part) = 1 Then
                PutInOrder NewLine(LINE_NOTE, part, 0, "This part stops here. 1 more change is not listed.")
            ElseIf mUnlisted(part) > 1 Then
                PutInOrder NewLine(LINE_NOTE, part, 0, "This part stops here. " & CStr(mUnlisted(part)) & _
                           " more changes are not listed.")
            End If
        End If
    Next part
End Sub

Private Sub PutInOrder(ByVal k As Long)
    mOrdered = mOrdered + 1
    mOrder(mOrdered) = k
End Sub

' ---------------------------------------------------------------------
'  A side read, and words
' ---------------------------------------------------------------------

' A side of a row as its parts: its formula from the = on, or empty, and
' its value's kind and text. A side is blank, a value as a row prints it,
' (formula "=...") or (formula "=..." <value>).
Private Sub ParseSide(ByVal sideText As String, ByRef formulaText As String, ByRef valueKind As Long, _
                      ByRef valueText As String)
    Dim p As Long
    formulaText = ""
    valueKind = VLA_Diff.DIFF_NONE
    valueText = ""
    If Left$(sideText, 9) = "(formula " Then
        p = 10
        formulaText = QuotedAt(sideText, p)
        If Mid$(sideText, p, 1) = " " Then
            ParseDatum Mid$(sideText, p + 1, Len(sideText) - p - 1), valueKind, valueText
        End If
    Else
        ParseDatum sideText, valueKind, valueText
    End If
End Sub

' A value as a row prints it: blank, a numeral, "a text", true or false,
' (error "#REF!"), (date "2026-12-28").
Private Sub ParseDatum(ByVal datum As String, ByRef valueKind As Long, ByRef valueText As String)
    Dim p As Long
    valueKind = VLA_Diff.DIFF_NONE
    valueText = ""
    If Len(datum) = 0 Or datum = "blank" Then Exit Sub
    If Left$(datum, 1) = """" Then
        p = 1
        valueText = QuotedAt(datum, p)
        valueKind = VLA_Diff.DIFF_TEXT
    ElseIf datum = "true" Or datum = "false" Then
        valueKind = VLA_Diff.DIFF_BOOL
        valueText = datum
    ElseIf Left$(datum, 7) = "(error " Then
        p = 8
        valueText = QuotedAt(datum, p)
        valueKind = VLA_Diff.DIFF_ERROR
    ElseIf Left$(datum, 6) = "(date " Then
        p = 7
        valueText = QuotedAt(datum, p)
        valueKind = VLA_Diff.DIFF_DATE
    Else
        valueKind = VLA_Diff.DIFF_NUMBER
        valueText = datum
    End If
End Sub

' The text a row quotes at place p of s, which holds its opening quote:
' each \\ a backslash and each \" a quote. p comes back past the closing
' quote.
Private Function QuotedAt(ByVal s As String, ByRef p As Long) As String
    Dim i As Long, startAt As Long, q As Long, b As Long
    Dim held As String
    Dim escapes As Boolean
    i = p + 1
    startAt = i
    Do
        q = InStr(i, s, """", vbBinaryCompare)
        b = InStr(i, s, "\", vbBinaryCompare)
        escapes = (b > 0)
        If escapes And q > 0 Then escapes = (b < q)
        If Not escapes Then Exit Do
        held = held & Mid$(s, startAt, b - startAt) & Mid$(s, b + 1, 1)
        i = b + 2
        startAt = i
    Loop
    If q = 0 Then q = Len(s) + 1
    QuotedAt = held & Mid$(s, startAt, q - startAt)
    p = q + 1
End Function

' A value in a sentence: a numeral written out, or the words its cell
' shows it in where there are any; a text in quotes; true, false and an
' error as they are.
Private Function ValueWords(ByVal valueKind As Long, ByVal valueText As String, _
                            ByVal asShown As String) As String
    Select Case valueKind
    Case VLA_Diff.DIFF_NUMBER
        If Len(asShown) > 0 Then
            ValueWords = asShown
        Else
            ValueWords = PlainNumber(valueText)
        End If
    Case VLA_Diff.DIFF_TEXT
        ValueWords = TextWords(valueText)
    Case VLA_Diff.DIFF_DATE
        ValueWords = "the date " & valueText
    Case VLA_Diff.DIFF_NONE
        ValueWords = "nothing"
    Case Else
        ValueWords = valueText
    End Select
End Function

' A text in a sentence: in quotes, or counted where it is long or runs
' over more than one line.
Private Function TextWords(ByVal s As String) As String
    Dim counted As Boolean
    counted = (Len(s) > QUOTE_MOST)
    If Not counted Then counted = (InStr(1, s, vbCr, vbBinaryCompare) > 0)
    If Not counted Then counted = (InStr(1, s, vbLf, vbBinaryCompare) > 0)
    If Not counted Then
        TextWords = Quoted(s)
    ElseIf Len(s) = 1 Then
        TextWords = "a text of 1 character"
    Else
        TextWords = "a text of " & CStr(Len(s)) & " characters"
    End If
End Function

' A formula in a sentence, the same way.
Private Function FormulaWords(ByVal formulaText As String) As String
    Dim counted As Boolean
    counted = (Len(formulaText) > FORMULA_MOST)
    If Not counted Then counted = (InStr(1, formulaText, vbCr, vbBinaryCompare) > 0)
    If Not counted Then counted = (InStr(1, formulaText, vbLf, vbBinaryCompare) > 0)
    If counted Then
        FormulaWords = "a formula of " & CStr(Len(formulaText)) & " characters"
    Else
        FormulaWords = "the formula " & Quoted(formulaText)
    End If
End Function

' What a name refers to, in a sentence: as it is, or counted where it is
' long or runs over more than one line, as a name that holds a function
' of its own does.
Private Function RefersWords(ByVal refersTo As String) As String
    Dim counted As Boolean
    counted = (Len(refersTo) > FORMULA_MOST)
    If Not counted Then counted = (InStr(1, refersTo, vbCr, vbBinaryCompare) > 0)
    If Not counted Then counted = (InStr(1, refersTo, vbLf, vbBinaryCompare) > 0)
    If counted Then
        RefersWords = "a formula of " & CStr(Len(refersTo)) & " characters"
    Else
        RefersWords = refersTo
    End If
End Function

' A text as a sentence quotes one: a quote inside it written twice.
Private Function Quoted(ByVal s As String) As String
    Quoted = """" & Replace(s, """", """""") & """"
End Function

' A sheet's name after "of sheet": as it is where it is letters, digits
' and underscores from a letter on, and in quotes otherwise.
Private Function SheetWords(ByVal sheetName As String) As String
    Dim i As Long, c As Long
    Dim bare As Boolean, isLetter As Boolean, isLater As Boolean
    bare = (Len(sheetName) > 0)
    For i = 1 To Len(sheetName)
        c = AscW(Mid$(sheetName, i, 1))
        isLetter = (c >= 65 And c <= 90) Or (c >= 97 And c <= 122)
        isLater = (c >= 48 And c <= 57) Or (c = 95)
        If Not isLetter Then
            If i = 1 Or Not isLater Then bare = False
        End If
    Next i
    If bare Then
        SheetWords = sheetName
    Else
        SheetWords = Quoted(sheetName)
    End If
End Function

' A numeral as a person reads one. VBA writes a small number or a large
' one with an exponent, 4.06834825061025E-02, and this writes the same
' digits out, 0.0406834825061025, where that takes no more than
' PLAIN_MOST places before the point or after it. By the digits alone:
' no number is made of it.
Private Function PlainNumber(ByVal numeral As String) As String
    Dim e As Long, expo As Long, dot As Long, pointAt As Long
    Dim mantissa As String, digits As String, sign As String, expoText As String
    PlainNumber = numeral
    e = InStr(1, numeral, "E", vbBinaryCompare)
    If e = 0 Then Exit Function
    mantissa = Left$(numeral, e - 1)
    expoText = Mid$(numeral, e + 1)
    If Left$(expoText, 1) = "+" Or Left$(expoText, 1) = "-" Then
        If Not AllDigits(Mid$(expoText, 2)) Then Exit Function
    ElseIf Not AllDigits(expoText) Then
        Exit Function
    End If
    If Len(expoText) > 5 Then Exit Function
    expo = CLng(expoText)
    If Left$(mantissa, 1) = "-" Then
        sign = "-"
        mantissa = Mid$(mantissa, 2)
    End If
    dot = InStr(1, mantissa, ".", vbBinaryCompare)
    If dot = 0 Then
        digits = mantissa
        pointAt = Len(mantissa)
    Else
        digits = Left$(mantissa, dot - 1) & Mid$(mantissa, dot + 1)
        pointAt = dot - 1
    End If
    If Not AllDigits(digits) Then Exit Function
    ' How many of the digits stand before the point.
    pointAt = pointAt + expo
    If pointAt > PLAIN_MOST Or pointAt < -PLAIN_MOST Then Exit Function
    If pointAt <= 0 Then
        PlainNumber = sign & "0." & String$(-pointAt, "0") & digits
    ElseIf pointAt >= Len(digits) Then
        PlainNumber = sign & digits & String$(pointAt - Len(digits), "0")
    Else
        PlainNumber = sign & Left$(digits, pointAt) & "." & Mid$(digits, pointAt + 1)
    End If
End Function

' Whether a text is digits and nothing else, and at least one.
Private Function AllDigits(ByVal s As String) As Boolean
    Dim i As Long, c As Long
    If Len(s) = 0 Then Exit Function
    For i = 1 To Len(s)
        c = AscW(Mid$(s, i, 1))
        If c < 48 Or c > 57 Then Exit Function
    Next i
    AllDigits = True
End Function

' How many times one text stands in another, no two of them overlapping.
Private Function CountOf(ByVal s As String, ByVal piece As String) As Long
    Dim p As Long, n As Long
    p = InStr(1, s, piece, vbBinaryCompare)
    Do While p > 0
        n = n + 1
        p = InStr(p + Len(piece), s, piece, vbBinaryCompare)
    Loop
    CountOf = n
End Function

' What the comparison counted under one word of its tally.
Private Function TallyNumber(ByVal word As String) As Long
    Dim parts() As String
    Dim k As Long
    If Len(mTally) = 0 Then Exit Function
    parts = Split(mTally, " ")
    k = 0
    Do While k < UBound(parts)
        If parts(k) = word Then
            TallyNumber = CLng(parts(k + 1))
            Exit Function
        End If
        k = k + 2
    Loop
End Function

' One more thing counted, 2 rows inserted, where there is any of it.
Private Sub AddCounted(ByRef items() As String, ByRef n As Long, ByVal howMany As Long, _
                       ByVal thing As String, ByVal done As String)
    If howMany = 0 Then Exit Sub
    n = n + 1
    If howMany = 1 Then
        items(n) = "1 " & thing & " " & done
    Else
        items(n) = CStr(howMany) & " " & thing & "s " & done
    End If
End Sub

' Things said one after the other: a; a and b; a, b, and c.
Private Function AndList(ByRef items() As String, ByVal n As Long) As String
    Dim k As Long
    Dim said As String
    If n = 1 Then
        AndList = items(1)
    ElseIf n = 2 Then
        AndList = items(1) & " and " & items(2)
    Else
        For k = 1 To n - 1
            said = said & items(k) & ", "
        Next k
        AndList = said & "and " & items(n)
    End If
End Function
