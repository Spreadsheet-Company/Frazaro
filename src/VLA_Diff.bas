Attribute VB_Name = "VLA_Diff"
Option Explicit
Option Private Module
Public Const VLA_DIFF_VERSION As String = "AXM.11"
' AXM.11, step 2: DiffRowIsTable, which tells a Table's row from a name's.
' The two are written alike, (changed "<key>" <old> <new>), and a reader
' that says a row in words (VLA_DiffList.bas) has to know which it is.
' Closed to cells as the other readers of a row are.
' SEC.35: a formula in a cell of any open workbook can call a public
' Function of this module by its name. These are not for cells, and each
' asks VLA_Provenance.VlaClosedToCells first: DiffSheet, DiffRun,
' DiffRows, DiffRow, DiffRowKind, DiffRowKey, DiffRowAtRow,
' DiffRowAtColumn, DiffRowOld, DiffRowNew, DiffTally and DiffText. The
' module says Option Private Module, which keeps its functions out of
' Excel's lists and closes nothing by itself.
' DiffCell stays open, the one entry a reader calls once a cell, and so
' DiffRun shuts the store before it compares (no sheet is open, so
' DiffCell keeps nothing) and empties VLA_Align's tables after: what a
' formula in a cell can still name here answers nothing about a workbook
' compared.
' AXM.11: WHAT CHANGED BETWEEN TWO WORKBOOKS, as rows. This is the
' comparison of `frazaro diff` (core/src/reflect/diff.rs, PORT.8 and
' PORT.19) written again in VBA, so that the add-in answers inside Excel,
' where a managed machine may not let Excel start the door. Pure: no Excel
' object, no file, nothing raised. A reader hands it two workbooks cell by
' cell (VLA_DiffHost.bas reads two that are open; the tests read the
' core's cases), DiffRun compares them, and the rows are read back one at
' a time. The Rust is the origin and this the port: the rows, their order
' and their counts are the door's, held case by case
' (scripts/reflect/diff_cases.txt, replayed by VLA_Tests_Diff.bas), so a
' rule changed in one is changed in the other.
'
' THE ROWS, in the door's notation and its fixed order:
'   (sheet-removed "<name>" <state>)   a sheet of the old workbook alone,
'   (sheet-added "<name>" <state>)     of the new alone,
'   (sheet-changed "<name>" <old> <new>)  a matched sheet's state;
'   (changed "<key>" <old> <new>)      a name or a Table, by key;
' then sheet by sheet in the new workbook's order,
'   (row-removed "<sheet>" <row>)      by its number in the old,
'   (row-added "<sheet>" <row>)        by its number in the new,
'   (column-removed "<sheet>" "<letters>"), (column-added ...),
'   (changed "<sheet>!<cell>" <old> <new>)  cell by cell.
' A side is blank, a value as a cell row prints it, (formula "=...") or
' (formula "=..." <value>). Sheets are matched by name without case, and
' a sheet in one workbook alone is never matched, so a renamed sheet is a
' removal and an addition.
'
' ROWS AND COLUMNS ARE FOUND BEFORE CELLS ARE COMPARED (VLA_Align.bas): a
' cell is compared with the one it was, its key the new workbook's
' address, and an old formula is read, and printed, as Excel would have
' rewritten it. A sheet is compared so only where that says less than
' comparing it by address, a row or column in one workbook alone weighed
' as the cells it holds and one more, so that an answer never wins by
' leaving out what a person typed or deleted. DiffRun(True) compares
' every cell with the one at its own address and looks for no row.
'
' A NUMBER is compared as a Double and printed as the text its reader
' gave, which this module never writes itself.

' What a cell holds besides its formula.
Public Const DIFF_NONE As Long = 0            ' a formula alone, no value kept
Public Const DIFF_NUMBER As Long = 1
Public Const DIFF_TEXT As Long = 2
Public Const DIFF_BOOL As Long = 3            ' its text true or false
Public Const DIFF_ERROR As Long = 4           ' its text the error's, #DIV/0!
Public Const DIFF_DATE As Long = 5            ' a date cell, as a file writes one
Public Const DIFF_UNREAD As Long = 6          ' a number's text no Double holds

' The kinds of row.
Public Const DIFF_SHEET_REMOVED As Long = 1
Public Const DIFF_SHEET_ADDED As Long = 2
Public Const DIFF_SHEET_CHANGED As Long = 3
Public Const DIFF_ROW_REMOVED As Long = 4
Public Const DIFF_ROW_ADDED As Long = 5
Public Const DIFF_COLUMN_REMOVED As Long = 6
Public Const DIFF_COLUMN_ADDED As Long = 7
Public Const DIFF_CHANGED As Long = 8

' What a walk of two versions of a sheet is for.
Private Const WALK_EDITS As Long = 0
Private Const WALK_WEIGH As Long = 1
Private Const WALK_TELL As Long = 2

' The sheets of both workbooks, the old one's side 0 and the new one's 1,
' each side in its own order; a sheet's cells are a run of the cells.
Private mShSide() As Long
Private mShName() As String
Private mShState() As String
Private mShFirst() As Long
Private mShCount() As Long
Private mShs As Long
Private mOpen As Long
Private mBegun As Boolean

' The cells, each sheet's in document order.
Private mRow() As Long
Private mCol() As Long
Private mKind() As Long
Private mText() As String
Private mNum() As Double
Private mFormula() As String
Private mCellCount As Long

' The names and the Tables.
Private mNmSide() As Long
Private mNmKey() As String
Private mNmRefers() As String
Private mNms As Long
Private mTbSide() As Long
Private mTbName() As String
Private mTbPlace() As String
Private mTbs As Long

' The rows of the last run, and what it counted.
Private mOutKind() As Long
Private mOutKey() As String
Private mOutRow() As Long
Private mOutCol() As Long
Private mOutOld() As String
Private mOutNew() As String
Private mOutTable() As Boolean
Private mOuts As Long
Private mSheetsRemoved As Long
Private mSheetsAdded As Long
Private mSheetsChanged As Long
Private mNamesChanged As Long
Private mTablesChanged As Long
Private mRowsRemoved As Long
Private mRowsAdded As Long
Private mColumnsRemoved As Long
Private mColumnsAdded As Long
Private mCellsChanged As Long
Private mCompared As Long

' Which sheets' rows or columns moved, by name without case: a place in
' mMovedRows and mMovedCols, whose place 0 is the sheet being weighed.
Private mMovedIndex As Object
Private mOwnIndex As Object
Private mMovedRows() As Long
Private mMovedCols() As Long
' What MovesBetween answers, 0 and 0 where the sheet is still.
Private mBestRows As Long
Private mBestCols As Long
' The old cells a walk passed over: those of a row or column taken out.
Private mWalkPassed As Long

' ---------------------------------------------------------------------
'  Two workbooks handed over
' ---------------------------------------------------------------------

' Empties the store.
Public Sub DiffBegin()
    mBegun = True
    mShs = 0
    mOpen = 0
    ReDim mShSide(1 To 8)
    ReDim mShName(1 To 8)
    ReDim mShState(1 To 8)
    ReDim mShFirst(1 To 8)
    ReDim mShCount(1 To 8)
    mCellCount = 0
    ReDim mRow(1 To 1024)
    ReDim mCol(1 To 1024)
    ReDim mKind(1 To 1024)
    ReDim mText(1 To 1024)
    ReDim mNum(1 To 1024)
    ReDim mFormula(1 To 1024)
    mNms = 0
    ReDim mNmSide(1 To 16)
    ReDim mNmKey(1 To 16)
    ReDim mNmRefers(1 To 16)
    mTbs = 0
    ReDim mTbSide(1 To 16)
    ReDim mTbName(1 To 16)
    ReDim mTbPlace(1 To 16)
    ClearRows
End Sub

Private Sub ClearRows()
    mOuts = 0
    ReDim mOutKind(1 To 64)
    ReDim mOutKey(1 To 64)
    ReDim mOutRow(1 To 64)
    ReDim mOutCol(1 To 64)
    ReDim mOutOld(1 To 64)
    ReDim mOutNew(1 To 64)
    ReDim mOutTable(1 To 64)
    mSheetsRemoved = 0
    mSheetsAdded = 0
    mSheetsChanged = 0
    mNamesChanged = 0
    mTablesChanged = 0
    mRowsRemoved = 0
    mRowsAdded = 0
    mColumnsRemoved = 0
    mColumnsAdded = 0
    mCellsChanged = 0
    mCompared = 0
End Sub

' The next sheet of a workbook, side 0 the old and 1 the new, in the
' workbook's own order; its state the word visible, hidden or very-hidden.
' The cells that follow are this sheet's. False where the side is neither.
Public Function DiffSheet(ByVal side As Long, ByVal sheetName As String, ByVal stateWord As String) As Boolean
    VLA_Provenance.VlaClosedToCells "DiffSheet"
    If Not mBegun Then DiffBegin
    mOpen = 0
    If side <> 0 And side <> 1 Then Exit Function
    mShs = mShs + 1
    If mShs > UBound(mShSide) Then
        ReDim Preserve mShSide(1 To mShs * 2)
        ReDim Preserve mShName(1 To mShs * 2)
        ReDim Preserve mShState(1 To mShs * 2)
        ReDim Preserve mShFirst(1 To mShs * 2)
        ReDim Preserve mShCount(1 To mShs * 2)
    End If
    mShSide(mShs) = side
    mShName(mShs) = sheetName
    mShState(mShs) = stateWord
    mShFirst(mShs) = mCellCount + 1
    mShCount(mShs) = 0
    mOpen = mShs
    DiffSheet = True
End Function

' The next cell of the sheet last given, in document order: row by row,
' and along a row. valueKind is one of the DIFF_ kinds above, valueText
' the value as a row prints it (a number's text, a text, true or false, an
' error's text), numberValue the value where the kind is DIFF_NUMBER, and
' formulaText the formula from its = on, or empty. False, and nothing
' kept, where no sheet was given, the place is off the sheet or not after
' the cell before, or the cell holds nothing.
Public Function DiffCell(ByVal rowNum As Long, ByVal colNum As Long, ByVal valueKind As Long, _
                         ByVal valueText As String, ByVal numberValue As Double, _
                         ByVal formulaText As String) As Boolean
    Dim last As Long
    If mOpen = 0 Then Exit Function
    If rowNum < 1 Or rowNum > VLA_Align.ALIGN_MAX_ROW Then Exit Function
    If colNum < 1 Or colNum > VLA_Align.ALIGN_MAX_COLUMN Then Exit Function
    If valueKind < DIFF_NONE Or valueKind > DIFF_UNREAD Then Exit Function
    If valueKind = DIFF_NONE And Len(formulaText) = 0 Then Exit Function
    If mShCount(mOpen) > 0 Then
        last = mCellCount
        If rowNum < mRow(last) Then Exit Function
        If rowNum = mRow(last) And colNum <= mCol(last) Then Exit Function
    End If
    mCellCount = mCellCount + 1
    If mCellCount > UBound(mRow) Then
        ReDim Preserve mRow(1 To mCellCount * 2)
        ReDim Preserve mCol(1 To mCellCount * 2)
        ReDim Preserve mKind(1 To mCellCount * 2)
        ReDim Preserve mText(1 To mCellCount * 2)
        ReDim Preserve mNum(1 To mCellCount * 2)
        ReDim Preserve mFormula(1 To mCellCount * 2)
    End If
    mRow(mCellCount) = rowNum
    mCol(mCellCount) = colNum
    mKind(mCellCount) = valueKind
    mText(mCellCount) = valueText
    If valueKind = DIFF_NUMBER Then mNum(mCellCount) = numberValue Else mNum(mCellCount) = 0#
    mFormula(mCellCount) = formulaText
    mShCount(mOpen) = mShCount(mOpen) + 1
    DiffCell = True
End Function

' A name of a workbook: its key as a name row spells it, Rate, or
' Model!Local for one that belongs to a sheet, and what it refers to.
Public Sub DiffName(ByVal side As Long, ByVal nameKey As String, ByVal refersTo As String)
    If Not mBegun Then DiffBegin
    mNms = mNms + 1
    If mNms > UBound(mNmSide) Then
        ReDim Preserve mNmSide(1 To mNms * 2)
        ReDim Preserve mNmKey(1 To mNms * 2)
        ReDim Preserve mNmRefers(1 To mNms * 2)
    End If
    mNmSide(mNms) = side
    mNmKey(mNms) = nameKey
    mNmRefers(mNms) = refersTo
End Sub

' A Table of a workbook: its name, and its place as DiffPlace spells it.
Public Sub DiffTable(ByVal side As Long, ByVal tableName As String, ByVal place As String)
    If Not mBegun Then DiffBegin
    mTbs = mTbs + 1
    If mTbs > UBound(mTbSide) Then
        ReDim Preserve mTbSide(1 To mTbs * 2)
        ReDim Preserve mTbName(1 To mTbs * 2)
        ReDim Preserve mTbPlace(1 To mTbs * 2)
    End If
    mTbSide(mTbs) = side
    mTbName(mTbs) = tableName
    mTbPlace(mTbs) = place
End Sub

' A Table's place: its sheet and its range, Data!A1:B5.
Public Function DiffPlace(ByVal sheetName As String, ByVal rangeText As String) As String
    DiffPlace = VLA_Refers.RefersQuoteSheet(sheetName) & "!" & rangeText
End Function

' ---------------------------------------------------------------------
'  The comparison
' ---------------------------------------------------------------------

' Compares the two workbooks handed over and keeps the rows; how many rows
' comes back. With byAddress every cell is compared with the one at its
' own address and no row or column is looked for.
Public Function DiffRun(ByVal byAddress As Boolean) As Long
    VLA_Provenance.VlaClosedToCells "DiffRun"
    Dim oldSh() As Long, newSh() As Long, matched() As Long, ownRows() As Long, ownCols() As Long
    Dim taken() As Boolean
    Dim nOld As Long, nNew As Long, i As Long, j As Long, k As Long, slots As Long, n As Long
    Dim firstOf As Object
    Dim folded As String, sheetName As String

    If Not mBegun Then DiffBegin
    ' SEC.35: the comparison takes no further cell from here. DiffCell is
    ' open to whoever can name it, a formula in a cell included, since a
    ' reader calls it once a cell and the guard's question once a cell
    ' would be most of a reading; it keeps nothing unless a sheet is open,
    ' and only DiffSheet, which is closed, opens one.
    mOpen = 0
    ClearRows
    VLA_Align.AlignBegin

    ' The sheets of each side, in order.
    ReDim oldSh(1 To mShs + 1)
    ReDim newSh(1 To mShs + 1)
    For k = 1 To mShs
        If mShSide(k) = 0 Then
            nOld = nOld + 1
            oldSh(nOld) = k
        Else
            nNew = nNew + 1
            newSh(nNew) = k
        End If
    Next k

    ' Each new sheet's match in the old workbook, by name without case:
    ' the first of that name.
    Set firstOf = CreateObject("Scripting.Dictionary")
    firstOf.CompareMode = vbBinaryCompare
    For i = 1 To nOld
        folded = VLA_Identity.Fold(mShName(oldSh(i)))
        If Not firstOf.Exists(folded) Then firstOf(folded) = i
    Next i
    ReDim matched(1 To nNew + 1)
    ReDim taken(1 To nOld + 1)
    For j = 1 To nNew
        folded = VLA_Identity.Fold(mShName(newSh(j)))
        If firstOf.Exists(folded) Then
            matched(j) = firstOf(folded)
            taken(matched(j)) = True
        End If
    Next j

    ' The sheets in one workbook alone, removed then added, then the
    ' matched sheets whose state changed.
    For i = 1 To nOld
        If Not taken(i) Then
            mSheetsRemoved = mSheetsRemoved + 1
            Emit DIFF_SHEET_REMOVED, mShName(oldSh(i)), 0, 0, mShState(oldSh(i)), ""
        End If
    Next i
    For j = 1 To nNew
        If matched(j) = 0 Then
            mSheetsAdded = mSheetsAdded + 1
            Emit DIFF_SHEET_ADDED, mShName(newSh(j)), 0, 0, "", mShState(newSh(j))
        End If
    Next j
    For j = 1 To nNew
        If matched(j) > 0 Then
            If mShState(oldSh(matched(j))) <> mShState(newSh(j)) Then
                mSheetsChanged = mSheetsChanged + 1
                Emit DIFF_SHEET_CHANGED, mShName(newSh(j)), 0, 0, mShState(oldSh(matched(j))), mShState(newSh(j))
            End If
        End If
    Next j

    ' Where the rows and columns of each matched sheet went, every sheet
    ' before the first row that depends on one: a name, or another sheet's
    ' formula, may refer to a sheet that moved.
    Set mMovedIndex = CreateObject("Scripting.Dictionary")
    mMovedIndex.CompareMode = vbBinaryCompare
    Set mOwnIndex = CreateObject("Scripting.Dictionary")
    mOwnIndex.CompareMode = vbBinaryCompare
    ReDim mMovedRows(0 To nNew + 1)
    ReDim mMovedCols(0 To nNew + 1)
    ReDim ownRows(1 To nNew + 1)
    ReDim ownCols(1 To nNew + 1)
    If Not byAddress Then
        For j = 1 To nNew
            If matched(j) > 0 Then
                MovesBetween oldSh(matched(j)), newSh(j)
                ownRows(j) = mBestRows
                ownCols(j) = mBestCols
            End If
        Next j
    End If
    For j = 1 To nNew
        If ownRows(j) > 0 Then
            slots = slots + 1
            mMovedRows(slots) = ownRows(j)
            mMovedCols(slots) = ownCols(j)
            mMovedIndex(VLA_Identity.Fold(mShName(newSh(j)))) = slots
        End If
    Next j

    TellNames

    ' The cells, one matched pair of sheets at a time.
    For j = 1 To nNew
        If matched(j) > 0 Then
            sheetName = mShName(newSh(j))
            If ownRows(j) > 0 Then TellLines sheetName, ownRows(j), ownCols(j)
            n = WalkPair(oldSh(matched(j)), newSh(j), ownRows(j), ownCols(j), mMovedIndex, WALK_TELL, _
                         VLA_Refers.RefersQuoteSheet(sheetName))
        End If
    Next j
    ' SEC.35: the tables of what the cells hold are emptied as the
    ' comparison ends. VLA_Align's AlignIdOfText and AlignIdOfNumber are
    ' open for the same reason DiffCell is, and each says whether it has
    ' met a content before; with the tables empty, that says nothing of
    ' the two workbooks just compared. The rows are kept: every reader of
    ' them is closed.
    VLA_Align.AlignBegin
    DiffRun = mOuts
End Function

' The names and the Tables, which share one list in a workbook: keyed by
' name without case, the old workbook first, so that the new one's
' spelling of a key wins, and told in the order of their keys.
Private Sub TellNames()
    Dim keyed As Object
    Dim sdKey() As String, sdOld() As String, sdNew() As String, keys() As String
    Dim sdHasOld() As Boolean, sdHasNew() As Boolean, sdTable() As Boolean
    Dim order() As Long
    Dim side As Long, k As Long, slot As Long, slots As Long, total As Long, gap As Long, i As Long, j As Long
    Dim held As String, movedText As String, oldSide As String, newSide As String
    Dim differs As Boolean
    total = mNms + mTbs
    If total = 0 Then Exit Sub
    Set keyed = CreateObject("Scripting.Dictionary")
    keyed.CompareMode = vbBinaryCompare
    ReDim sdKey(1 To total)
    ReDim sdOld(1 To total)
    ReDim sdNew(1 To total)
    ReDim keys(1 To total)
    ReDim sdHasOld(1 To total)
    ReDim sdHasNew(1 To total)
    ReDim sdTable(1 To total)
    For side = 0 To 1
        For k = 1 To mNms
            If mNmSide(k) = side Then
                slot = SlotOf(keyed, VLA_Identity.Fold(mNmKey(k)), keys, slots)
                sdKey(slot) = mNmKey(k)
                If side = 0 Then
                    sdOld(slot) = mNmRefers(k)
                    sdHasOld(slot) = True
                Else
                    sdNew(slot) = mNmRefers(k)
                    sdHasNew(slot) = True
                End If
            End If
        Next k
        For k = 1 To mTbs
            If mTbSide(k) = side Then
                slot = SlotOf(keyed, VLA_Identity.Fold(mTbName(k)), keys, slots)
                sdKey(slot) = mTbName(k)
                sdTable(slot) = True
                If side = 0 Then
                    sdOld(slot) = mTbPlace(k)
                    sdHasOld(slot) = True
                Else
                    sdNew(slot) = mTbPlace(k)
                    sdHasNew(slot) = True
                End If
            End If
        Next k
    Next side

    ' The keys in the order of their code points, by a sort of their
    ' places: each key stands once.
    ReDim order(1 To slots)
    For i = 1 To slots
        order(i) = i
    Next i
    gap = slots \ 2
    Do While gap > 0
        For i = gap + 1 To slots
            slot = order(i)
            j = i
            Do While j > gap
                If Not TextBelow(keys(slot), keys(order(j - gap))) Then Exit Do
                order(j) = order(j - gap)
                j = j - gap
            Loop
            order(j) = slot
        Next i
        gap = gap \ 2
    Loop

    For i = 1 To slots
        slot = order(i)
        ' An old text is read as Excel would have rewritten it.
        held = sdOld(slot)
        If sdHasOld(slot) Then
            If FormulaMoved(sdOld(slot), 0, 0, mMovedIndex, movedText) Then held = movedText
        End If
        differs = (sdHasOld(slot) <> sdHasNew(slot))
        If Not differs Then differs = (held <> sdNew(slot))
        If differs Then
            If sdTable(slot) Then
                mTablesChanged = mTablesChanged + 1
            Else
                mNamesChanged = mNamesChanged + 1
            End If
            oldSide = "blank"
            If sdHasOld(slot) Then
                If Told(sdOld(slot), 0, 0, mMovedIndex, movedText) Then
                    oldSide = Quoted(movedText)
                Else
                    oldSide = Quoted(sdOld(slot))
                End If
            End If
            newSide = "blank"
            If sdHasNew(slot) Then newSide = Quoted(sdNew(slot))
            Emit DIFF_CHANGED, sdKey(slot), 0, 0, oldSide, newSide
            mOutTable(mOuts) = sdTable(slot)
        End If
    Next i
End Sub

' The place of a key among the names and Tables, a new one where the key
' is new.
Private Function SlotOf(ByVal keyed As Object, ByVal folded As String, ByRef keys() As String, _
                        ByRef slots As Long) As Long
    If keyed.Exists(folded) Then
        SlotOf = keyed(folded)
    Else
        slots = slots + 1
        keyed(folded) = slots
        keys(slots) = folded
        SlotOf = slots
    End If
End Function

' A moved sheet's rows taken out and put in, then its columns.
Private Sub TellLines(ByVal sheetName As String, ByVal rowsAxis As Long, ByVal colsAxis As Long)
    Dim places() As Long
    Dim n As Long, k As Long
    n = VLA_Align.AlignRemoved(rowsAxis, True, places)
    For k = 1 To n
        mRowsRemoved = mRowsRemoved + 1
        Emit DIFF_ROW_REMOVED, sheetName, places(k), 0, "", ""
    Next k
    n = VLA_Align.AlignAdded(rowsAxis, True, places)
    For k = 1 To n
        mRowsAdded = mRowsAdded + 1
        Emit DIFF_ROW_ADDED, sheetName, places(k), 0, "", ""
    Next k
    n = VLA_Align.AlignRemoved(colsAxis, True, places)
    For k = 1 To n
        mColumnsRemoved = mColumnsRemoved + 1
        Emit DIFF_COLUMN_REMOVED, sheetName, 0, places(k), "", ""
    Next k
    n = VLA_Align.AlignAdded(colsAxis, True, places)
    For k = 1 To n
        mColumnsAdded = mColumnsAdded + 1
        Emit DIFF_COLUMN_ADDED, sheetName, 0, places(k), "", ""
    Next k
End Sub

' Where a sheet's rows and columns went, into mBestRows and mBestCols:
' found where that says less than comparing by address does, and still, 0
' and 0, everywhere else.
Private Sub MovesBetween(ByVal oldSheet As Long, ByVal newSheet As Long)
    Dim oldRows() As Long, oldCols() As Long, oldIds() As Long
    Dim newRows() As Long, newCols() As Long, newIds() As Long
    Dim wayRows(1 To 3) As Long, wayCols(1 To 3) As Long
    Dim n As Long, m As Long, i As Long, c As Long, ways As Long, k As Long
    Dim bothRows As Long, bothCols As Long, best As Long, w As Long
    mBestRows = 0
    mBestCols = 0
    ' What a person changed, and not what recalculation did: one such cell
    ' or none, and no row moved.
    If WalkPair(oldSheet, newSheet, 0, 0, Nothing, WALK_EDITS, "") < 2 Then Exit Sub

    n = mShCount(oldSheet)
    ReDim oldRows(1 To n + 1)
    ReDim oldCols(1 To n + 1)
    ReDim oldIds(1 To n + 1)
    c = mShFirst(oldSheet)
    For i = 1 To n
        oldRows(i) = mRow(c)
        oldCols(i) = mCol(c)
        oldIds(i) = ContentOf(c)
        c = c + 1
    Next i
    m = mShCount(newSheet)
    ReDim newRows(1 To m + 1)
    ReDim newCols(1 To m + 1)
    ReDim newIds(1 To m + 1)
    c = mShFirst(newSheet)
    For i = 1 To m
        newRows(i) = mRow(c)
        newCols(i) = mCol(c)
        newIds(i) = ContentOf(c)
        c = c + 1
    Next i

    VLA_Align.AlignSheet oldRows, oldCols, oldIds, n, newRows, newCols, newIds, m, bothRows, bothCols
    ' Three ways where both moved: the rows alone, the columns alone, both.
    If Not VLA_Align.AlignIsStill(bothRows) Then
        If Not VLA_Align.AlignIsStill(bothCols) Then
            wayRows(1) = VLA_Align.AlignRows(oldRows, oldCols, oldIds, n, newRows, newCols, newIds, m)
            wayCols(1) = VLA_Align.AlignStill(VLA_Align.ALIGN_MAX_COLUMN)
            wayRows(2) = VLA_Align.AlignStill(VLA_Align.ALIGN_MAX_ROW)
            wayCols(2) = bothCols
            ways = 2
        End If
    End If
    ways = ways + 1
    wayRows(ways) = bothRows
    wayCols(ways) = bothCols

    mOwnIndex.RemoveAll
    mOwnIndex(VLA_Identity.Fold(mShName(newSheet))) = 0
    best = Weight(oldSheet, newSheet, 0, 0)
    For k = 1 To ways
        If Not (VLA_Align.AlignIsStill(wayRows(k)) And VLA_Align.AlignIsStill(wayCols(k))) Then
            w = Weight(oldSheet, newSheet, wayRows(k), wayCols(k))
            If w < best Then
                best = w
                mBestRows = wayRows(k)
                mBestCols = wayCols(k)
            End If
        End If
    Next k
End Sub

' How much an answer has to say of a sheet: a row for each cell changed,
' those of a row or column put in among them, and for each one taken out
' the cells it held, and one more for each put in or taken out. The axes
' are 0 and 0 for the answer that nothing moved.
Private Function Weight(ByVal oldSheet As Long, ByVal newSheet As Long, _
                        ByVal rowsAxis As Long, ByVal colsAxis As Long) As Long
    Dim places() As Long
    Dim changed As Long
    If rowsAxis = 0 Then
        Weight = WalkPair(oldSheet, newSheet, 0, 0, Nothing, WALK_WEIGH, "")
        Exit Function
    End If
    mMovedRows(0) = rowsAxis
    mMovedCols(0) = colsAxis
    changed = WalkPair(oldSheet, newSheet, rowsAxis, colsAxis, mOwnIndex, WALK_WEIGH, "")
    Weight = changed + mWalkPassed _
           + VLA_Align.AlignRemoved(rowsAxis, False, places) + VLA_Align.AlignAdded(rowsAxis, False, places) _
           + VLA_Align.AlignRemoved(colsAxis, False, places) + VLA_Align.AlignAdded(colsAxis, False, places)
End Function

' Two versions of a sheet cell by cell in document order, each old cell
' beside the one it became: a cell of a row or column put in stands beside
' nothing, and those of one taken out are passed over and counted in
' mWalkPassed. The axes are 0 and 0 where the sheet is still. What it is
' for decides what a pair of cells does, and what comes back: the cells a
' person changed, two at the most (WALK_EDITS); the cells that differ
' (WALK_WEIGH); or the same with each told as a row (WALK_TELL).
Private Function WalkPair(ByVal oldSheet As Long, ByVal newSheet As Long, _
                          ByVal rowsAxis As Long, ByVal colsAxis As Long, _
                          ByVal movedIndex As Object, ByVal what As Long, ByVal prefix As String) As Long
    Dim i As Long, endOld As Long, j As Long, endNew As Long
    Dim oldRow As Long, oldCol As Long, atRow As Long, atCol As Long
    Dim a As Long, b As Long, found As Long
    Dim waiting As Boolean, same As Boolean
    i = mShFirst(oldSheet)
    endOld = i + mShCount(oldSheet)
    j = mShFirst(newSheet)
    endNew = j + mShCount(newSheet)
    mWalkPassed = 0
    Do
        ' The next old cell that still stands, and where.
        If Not waiting Then
            Do While i < endOld
                If rowsAxis = 0 Then
                    oldRow = mRow(i)
                    oldCol = mCol(i)
                Else
                    oldCol = 0
                    oldRow = VLA_Align.AlignNewOf(rowsAxis, mRow(i))
                    If oldRow > 0 Then oldCol = VLA_Align.AlignNewOf(colsAxis, mCol(i))
                End If
                If oldCol > 0 Then
                    waiting = True
                    Exit Do
                End If
                mWalkPassed = mWalkPassed + 1
                i = i + 1
            Loop
        End If
        ' The place that comes first of the two.
        If waiting Then
            atRow = oldRow
            atCol = oldCol
            If j < endNew Then
                If mRow(j) < atRow Then
                    atRow = mRow(j)
                    atCol = mCol(j)
                ElseIf mRow(j) = atRow Then
                    If mCol(j) < atCol Then atCol = mCol(j)
                End If
            End If
        ElseIf j < endNew Then
            atRow = mRow(j)
            atCol = mCol(j)
        Else
            Exit Do
        End If
        a = 0
        b = 0
        If waiting Then
            If oldRow = atRow And oldCol = atCol Then
                a = i
                i = i + 1
                waiting = False
            End If
        End If
        If j < endNew Then
            If mRow(j) = atRow And mCol(j) = atCol Then
                b = j
                j = j + 1
            End If
        End If

        Select Case what
        Case WALK_EDITS
            ' A formula left as it was whose result moved was recalculated.
            same = False
            If a > 0 And b > 0 Then
                If Len(mFormula(a)) > 0 Then same = (mFormula(a) = mFormula(b))
            End If
            If Not same Then same = SameCell(a, b, 0, 0, Nothing)
            If Not same Then
                found = found + 1
                If found = 2 Then Exit Do
            End If
        Case WALK_WEIGH
            If Not SameCell(a, b, rowsAxis, colsAxis, movedIndex) Then found = found + 1
        Case Else
            mCompared = mCompared + 1
            If Not SameCell(a, b, rowsAxis, colsAxis, movedIndex) Then
                mCellsChanged = mCellsChanged + 1
                found = found + 1
                TellCell prefix, atRow, atCol, a, b, rowsAxis, colsAxis, movedIndex
            End If
        End Select
    Loop
    WalkPair = found
End Function

' Whether a cell holds what it held, each a place among the cells or 0 for
' none: the same value, and the same formula once the old one is read as
' Excel would have rewritten it.
Private Function SameCell(ByVal a As Long, ByVal b As Long, ByVal homeRows As Long, ByVal homeCols As Long, _
                          ByVal movedIndex As Object) As Boolean
    Dim movedText As String
    If a = 0 Or b = 0 Then
        SameCell = (a = 0 And b = 0)
        Exit Function
    End If
    If Not SameHeld(a, b) Then Exit Function
    If Len(mFormula(a)) = 0 Then
        SameCell = (Len(mFormula(b)) = 0)
    ElseIf Len(mFormula(b)) = 0 Then
        SameCell = False
    ElseIf FormulaMoved(mFormula(a), homeRows, homeCols, movedIndex, movedText) Then
        SameCell = (movedText = mFormula(b))
    Else
        SameCell = (mFormula(a) = mFormula(b))
    End If
End Function

' Whether two cells hold one value: two numbers where they are equal, and
' every other value by its kind and its text.
Private Function SameHeld(ByVal a As Long, ByVal b As Long) As Boolean
    Dim ka As Long, kb As Long
    ka = mKind(a)
    kb = mKind(b)
    If ka = DIFF_NUMBER And kb = DIFF_NUMBER Then
        SameHeld = (mNum(a) = mNum(b))
    ElseIf (ka = DIFF_NUMBER Or ka = DIFF_UNREAD) And (kb = DIFF_NUMBER Or kb = DIFF_UNREAD) Then
        SameHeld = (mText(a) = mText(b))
    ElseIf ka = kb Then
        If ka = DIFF_NONE Then SameHeld = True Else SameHeld = (mText(a) = mText(b))
    End If
End Function

' An old formula's text as it reads once the rows and columns have moved,
' into outText; False where nothing it names did. The axes are the
' formula's own sheet's, 0 and 0 where that sheet is still.
Private Function FormulaMoved(ByVal formulaText As String, ByVal homeRows As Long, ByVal homeCols As Long, _
                              ByVal movedIndex As Object, ByRef outText As String) As Boolean
    If homeRows = 0 Then
        If movedIndex Is Nothing Then Exit Function
        If movedIndex.Count = 0 Then Exit Function
        If InStr(1, formulaText, "!", vbBinaryCompare) = 0 Then Exit Function
    End If
    FormulaMoved = VLA_Align.AlignMovedFormula(formulaText, homeRows, homeCols, movedIndex, _
                                               mMovedRows, mMovedCols, outText)
End Function

' An old text as a row prints it: as it reads once the rows and columns
' have moved, but as the old workbook holds it where what it named was
' taken out, since #REF! would not say what went.
Private Function Told(ByVal formulaText As String, ByVal homeRows As Long, ByVal homeCols As Long, _
                      ByVal movedIndex As Object, ByRef outText As String) As Boolean
    If FormulaMoved(formulaText, homeRows, homeCols, movedIndex, outText) Then
        Told = (CountOf(outText, "#REF!") = CountOf(formulaText, "#REF!"))
    End If
End Function

' One cell that differs, as its row.
Private Sub TellCell(ByVal prefix As String, ByVal atRow As Long, ByVal atCol As Long, _
                     ByVal a As Long, ByVal b As Long, ByVal homeRows As Long, ByVal homeCols As Long, _
                     ByVal movedIndex As Object)
    Dim toldText As String, oldSide As String, newSide As String
    If a = 0 Then
        oldSide = "blank"
    ElseIf Len(mFormula(a)) = 0 Then
        oldSide = SideOf(a, "")
    ElseIf Told(mFormula(a), homeRows, homeCols, movedIndex, toldText) Then
        oldSide = SideOf(a, toldText)
    Else
        oldSide = SideOf(a, mFormula(a))
    End If
    If b = 0 Then newSide = "blank" Else newSide = SideOf(b, mFormula(b))
    Emit DIFF_CHANGED, prefix & "!" & VLA_Refers.RefersColumnLetters(atCol) & CStr(atRow), atRow, atCol, _
         oldSide, newSide
End Sub

' A cell's side as its datum, under the formula text given: the value,
' (formula "=...") or (formula "=..." <value>).
Private Function SideOf(ByVal c As Long, ByVal formulaText As String) As String
    If Len(formulaText) > 0 Then
        If mKind(c) = DIFF_NONE Then
            SideOf = "(formula " & Quoted(formulaText) & ")"
        Else
            SideOf = "(formula " & Quoted(formulaText) & " " & DatumOf(c) & ")"
        End If
    ElseIf mKind(c) = DIFF_NONE Then
        SideOf = "blank"
    Else
        SideOf = DatumOf(c)
    End If
End Function

' A cell's value as a datum.
Private Function DatumOf(ByVal c As Long) As String
    Select Case mKind(c)
    Case DIFF_TEXT
        DatumOf = Quoted(mText(c))
    Case DIFF_ERROR
        DatumOf = "(error " & Quoted(mText(c)) & ")"
    Case DIFF_DATE
        DatumOf = "(date " & Quoted(mText(c)) & ")"
    Case Else
        DatumOf = mText(c)
    End Select
End Function

' What a cell holds that putting a row in leaves alone, as VLA_Align's id
' of it: a formula's text less its references, or the constant.
Private Function ContentOf(ByVal c As Long) As Long
    If Len(mFormula(c)) > 0 Then
        ContentOf = VLA_Align.AlignIdOfText(0, VLA_Align.AlignSkeleton(mFormula(c)))
    Else
        Select Case mKind(c)
        Case DIFF_NUMBER
            ContentOf = VLA_Align.AlignIdOfNumber(mNum(c))
        Case DIFF_UNREAD
            ContentOf = VLA_Align.AlignIdOfText(2, mText(c))
        Case DIFF_NONE
            ContentOf = VLA_Align.AlignIdOfText(4, "")
        Case Else
            ContentOf = VLA_Align.AlignIdOfText(3, DatumOf(c))
        End Select
    End If
End Function

' A text as a VLA string literal.
Private Function Quoted(ByVal s As String) As String
    Quoted = """" & Replace(Replace(s, "\", "\\"), """", "\""") & """"
End Function

' How many times one text stands in another, no two of them overlapping.
Private Function CountOf(ByVal s As String, ByVal part As String) As Long
    Dim p As Long, n As Long
    p = InStr(1, s, part, vbBinaryCompare)
    Do While p > 0
        n = n + 1
        p = InStr(p + Len(part), s, part, vbBinaryCompare)
    Loop
    CountOf = n
End Function

' Whether one text stands before another in the order of their code
' points, the order the door keeps its keys in: a unit of a character
' beyond the first 65,536 stands after every unit of one within them.
Private Function TextBelow(ByVal a As String, ByVal b As String) As Boolean
    Dim i As Long, n As Long, x As Long, y As Long
    n = Len(a)
    If Len(b) < n Then n = Len(b)
    For i = 1 To n
        x = AscW(Mid$(a, i, 1))
        y = AscW(Mid$(b, i, 1))
        If x <> y Then
            TextBelow = (UnitPlace(x) < UnitPlace(y))
            Exit Function
        End If
    Next i
    TextBelow = (Len(a) < Len(b))
End Function

' A UTF-16 unit's place in the order of code points.
Private Function UnitPlace(ByVal unit As Long) As Long
    If unit < 0 Then unit = unit + 65536
    If unit >= 57344 Then
        UnitPlace = unit - 2048
    ElseIf unit >= 55296 Then
        UnitPlace = unit + 8192
    Else
        UnitPlace = unit
    End If
End Function

Private Sub Emit(ByVal rowKind As Long, ByVal key As String, ByVal rowNum As Long, ByVal colNum As Long, _
                 ByVal oldSide As String, ByVal newSide As String)
    mOuts = mOuts + 1
    If mOuts > UBound(mOutKind) Then
        ReDim Preserve mOutKind(1 To mOuts * 2)
        ReDim Preserve mOutKey(1 To mOuts * 2)
        ReDim Preserve mOutRow(1 To mOuts * 2)
        ReDim Preserve mOutCol(1 To mOuts * 2)
        ReDim Preserve mOutOld(1 To mOuts * 2)
        ReDim Preserve mOutNew(1 To mOuts * 2)
        ReDim Preserve mOutTable(1 To mOuts * 2)
    End If
    mOutKind(mOuts) = rowKind
    mOutKey(mOuts) = key
    mOutRow(mOuts) = rowNum
    mOutCol(mOuts) = colNum
    mOutOld(mOuts) = oldSide
    mOutNew(mOuts) = newSide
End Sub

' ---------------------------------------------------------------------
'  The rows read back
' ---------------------------------------------------------------------

' How many rows the last run kept.
Public Function DiffRows() As Long
    VLA_Provenance.VlaClosedToCells "DiffRows"
    DiffRows = mOuts
End Function

' One row as the door prints it, without a line break; empty where there
' is no such row.
Public Function DiffRow(ByVal i As Long) As String
    VLA_Provenance.VlaClosedToCells "DiffRow"
    If i < 1 Or i > mOuts Then Exit Function
    Select Case mOutKind(i)
    Case DIFF_SHEET_REMOVED
        DiffRow = "(sheet-removed " & Quoted(mOutKey(i)) & " " & mOutOld(i) & ")"
    Case DIFF_SHEET_ADDED
        DiffRow = "(sheet-added " & Quoted(mOutKey(i)) & " " & mOutNew(i) & ")"
    Case DIFF_SHEET_CHANGED
        DiffRow = "(sheet-changed " & Quoted(mOutKey(i)) & " " & mOutOld(i) & " " & mOutNew(i) & ")"
    Case DIFF_ROW_REMOVED
        DiffRow = "(row-removed " & Quoted(mOutKey(i)) & " " & CStr(mOutRow(i)) & ")"
    Case DIFF_ROW_ADDED
        DiffRow = "(row-added " & Quoted(mOutKey(i)) & " " & CStr(mOutRow(i)) & ")"
    Case DIFF_COLUMN_REMOVED
        DiffRow = "(column-removed " & Quoted(mOutKey(i)) & " " & _
                  Quoted(VLA_Refers.RefersColumnLetters(mOutCol(i))) & ")"
    Case DIFF_COLUMN_ADDED
        DiffRow = "(column-added " & Quoted(mOutKey(i)) & " " & _
                  Quoted(VLA_Refers.RefersColumnLetters(mOutCol(i))) & ")"
    Case Else
        DiffRow = "(changed " & Quoted(mOutKey(i)) & " " & mOutOld(i) & " " & mOutNew(i) & ")"
    End Select
End Function

' A row's parts, for a reader that says them in its own words. Its kind,
' one of the DIFF_ kinds of row, 0 where there is no such row.
Public Function DiffRowKind(ByVal i As Long) As Long
    VLA_Provenance.VlaClosedToCells "DiffRowKind"
    If i >= 1 And i <= mOuts Then DiffRowKind = mOutKind(i)
End Function

' The sheet's name; for a changed row its key, Model!B3, Rate or Sales.
Public Function DiffRowKey(ByVal i As Long) As String
    VLA_Provenance.VlaClosedToCells "DiffRowKey"
    If i >= 1 And i <= mOuts Then DiffRowKey = mOutKey(i)
End Function

' The row of a row taken out or put in, and of a changed cell; 0 otherwise.
Public Function DiffRowAtRow(ByVal i As Long) As Long
    VLA_Provenance.VlaClosedToCells "DiffRowAtRow"
    If i >= 1 And i <= mOuts Then DiffRowAtRow = mOutRow(i)
End Function

' The column, the same way.
Public Function DiffRowAtColumn(ByVal i As Long) As Long
    VLA_Provenance.VlaClosedToCells "DiffRowAtColumn"
    If i >= 1 And i <= mOuts Then DiffRowAtColumn = mOutCol(i)
End Function

' Whether a changed row is a Table's. A Table's row and a name's are
' written alike, and both have no row and no column.
Public Function DiffRowIsTable(ByVal i As Long) As Boolean
    VLA_Provenance.VlaClosedToCells "DiffRowIsTable"
    If i >= 1 And i <= mOuts Then DiffRowIsTable = mOutTable(i)
End Function

' A changed row's old side and its new, each as its datum; a sheet's old
' state and its new.
Public Function DiffRowOld(ByVal i As Long) As String
    VLA_Provenance.VlaClosedToCells "DiffRowOld"
    If i >= 1 And i <= mOuts Then DiffRowOld = mOutOld(i)
End Function

Public Function DiffRowNew(ByVal i As Long) As String
    VLA_Provenance.VlaClosedToCells "DiffRowNew"
    If i >= 1 And i <= mOuts Then DiffRowNew = mOutNew(i)
End Function

' What the last run counted, as the door's --counts prints it.
Public Function DiffTally() As String
    VLA_Provenance.VlaClosedToCells "DiffTally"
    DiffTally = "sheets-removed " & CStr(mSheetsRemoved) & " sheets-added " & CStr(mSheetsAdded) & _
                 " sheets-changed " & CStr(mSheetsChanged) & " names " & CStr(mNamesChanged) & _
                 " tables " & CStr(mTablesChanged) & " rows-removed " & CStr(mRowsRemoved) & _
                 " rows-added " & CStr(mRowsAdded) & " columns-removed " & CStr(mColumnsRemoved) & _
                 " columns-added " & CStr(mColumnsAdded) & " cells " & CStr(mCellsChanged) & _
                 " compared " & CStr(mCompared)
End Function

' Every row of the last run as one text, each ending in a line feed.
Public Function DiffText() As String
    VLA_Provenance.VlaClosedToCells "DiffText"
    Dim lines() As String
    Dim i As Long
    If mOuts = 0 Then Exit Function
    ReDim lines(0 To mOuts - 1)
    For i = 1 To mOuts
        lines(i - 1) = DiffRow(i)
    Next i
    DiffText = Join(lines, vbLf) & vbLf
End Function
