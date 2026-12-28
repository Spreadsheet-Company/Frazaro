Attribute VB_Name = "VLA_DiffHost"
Option Explicit
Option Private Module
Public Const VLA_DIFFHOST_VERSION As String = "SEC.35"
' SEC.35: a formula in a cell of any open workbook can call a public
' Function of this module by its name. These are not for cells, and each
' asks VLA_Provenance.VlaClosedToCells first: VlaDiffWorkbooks and
' VlaDiffWhyNot. The module says Option Private Module, which keeps its
' functions out of Excel's lists and closes nothing by itself.
' A comparison that compared nothing now empties the store it had begun to
' fill.
' AXM.11: TWO OPEN WORKBOOKS READ FOR THE COMPARISON. VLA_Diff.bas compares
' what a reader hands it and touches no workbook; this is the reader for
' two workbooks that are open in Excel. It opens nothing, writes to no
' cell and no file and changes no setting: it reads each sheet's used
' cells, the names and the Tables, hands them over and asks for the rows.
'
' WHAT A CELL CAN REACH. The add-in ships this module, and a public
' Function of a module it ships can be typed into a cell of any workbook.
' So nothing here takes a workbook's name or a file's path: the one entry
' takes the two workbooks themselves, which a cell has no way to hand
' over. The entry by two names, which prints the rows or writes them to a
' file, is the developer's: VlaDiffOpen, in VLA_Tests_Diff.bas, which no
' add-in holds.
'
' WHAT THIS READS, AND WHERE IT IS NOT THE DOOR'S READING. The door reads
' a saved file, and this reads what Excel holds, so the two answer alike
' wherever the two spell alike, and differ in three places:
'   A number is a Double here and is printed in fifteen digits, as VBA
'   writes one. A file spells up to seventeen. Two numbers are compared as
'   numbers, so what is found changed is the same; a number that takes
'   more than fifteen digits is printed shorter than the door prints it.
'   A formula is Excel's text of it, .Formula: a function newer than the
'   file format is XLOOKUP here and _xlfn.XLOOKUP in a file, and a
'   reference into a Table is as Excel shows it.
'   A name Excel keeps for itself is Print_Area here and _xlnm.Print_Area
'   in a file.
' A formula that fills several cells, entered as an array or spilling, is
' the formula of its first cell alone, as a file holds it; the cells it
' fills hold their values.
'
' WHAT HAS RUN WHERE. In Excel, at the owner's hands, 2026-12-18: the
' repository's two ledger pairs, scripts/reflect/ledger.xlsx beside its
' copy with rows moved and its copy with a column moved, and the rows came
' out the door's own, byte for byte. Those workbooks hold two sheets,
' numbers, texts, formulas, one error and one name that moved with its
' cell. What they do not hold has not run in Excel. It was run outside it,
' where every procedure from ReadBook down met a stand-in for Excel's
' objects over the cases the comparison is held to, or it was only read: a
' Table, a hidden sheet, a sheet added, removed or renamed, a truth value,
' a text that begins with =, a formula that fills several cells, a sheet
' read in more than one band, and the refusal of a sheet past twenty
' million cells.

' A sheet's state, as Excel numbers it.
Private Const SHEET_VISIBLE As Long = -1
Private Const SHEET_VERY_HIDDEN As Long = 2

' How many cells one read of a sheet takes at a time, and the most a
' sheet's used range may hold: past that the sheet is not read and nothing
' is compared, since a used range can be the whole sheet, which no reading
' cell by cell finishes.
Private Const BAND_CELLS As Long = 200000
Private Const MOST_CELLS As Double = 20000000#

' Why the last comparison compared nothing, or empty.
Private mWhyNot As String

' The rows between two open workbooks, a row a line, in the door's
' notation and its order. Empty where nothing changed, and where nothing
' was compared, which VlaDiffWhyNot then says.
Public Function VlaDiffWorkbooks(ByVal oldBook As Object, ByVal newBook As Object, _
                                 Optional ByVal byAddress As Boolean = False) As String
    VLA_Provenance.VlaClosedToCells "VlaDiffWorkbooks"
    mWhyNot = ""
    VLA_Diff.DiffBegin
    If oldBook Is Nothing Or newBook Is Nothing Then
        mWhyNot = "a workbook to compare is missing"
        Exit Function
    End If
    If ReadBook(0, oldBook) Then
        If ReadBook(1, newBook) Then
            VLA_Diff.DiffRun byAddress
            VlaDiffWorkbooks = VLA_Diff.DiffText()
            Exit Function
        End If
    End If
    ' SEC.35: what was read of the two workbooks is let go, so that a
    ' comparison that compared nothing leaves none of it in the store.
    VLA_Diff.DiffBegin
End Function

' Why the last VlaDiffWorkbooks compared nothing; empty where it compared.
Public Function VlaDiffWhyNot() As String
    VLA_Provenance.VlaClosedToCells "VlaDiffWhyNot"
    VlaDiffWhyNot = mWhyNot
End Function

' ---------------------------------------------------------------------
'  One workbook handed to the comparison
' ---------------------------------------------------------------------

' Every sheet in the workbook's order, a worksheet's cells and Tables with
' it, then the names. False, and why in mWhyNot, where a sheet is past
' what this reads or the comparison did not take what it was handed.
Private Function ReadBook(ByVal side As Long, ByVal book As Object) As Boolean
    Dim sh As Object, tb As Object, nm As Object
    Dim refersTo As String
    mWhyNot = ""
    For Each sh In book.Sheets
        If Not VLA_Diff.DiffSheet(side, sh.Name, StateWord(sh.Visible)) Then
            mWhyNot = "sheet " & sh.Name & " was not taken"
            Exit Function
        End If
        If TypeName(sh) = "Worksheet" Then
            If Not ReadCells(sh) Then Exit Function
            For Each tb In sh.ListObjects
                VLA_Diff.DiffTable side, tb.Name, VLA_Diff.DiffPlace(sh.Name, tb.Range.Address(False, False))
            Next tb
        End If
    Next sh
    For Each nm In book.Names
        refersTo = RefersOf(nm)
        If Left$(refersTo, 1) = "=" Then refersTo = Mid$(refersTo, 2)
        VLA_Diff.DiffName side, NameKeyOf(nm.Name), refersTo
    Next nm
    ReadBook = True
End Function

' What a name refers to, as Excel writes it; empty where Excel gives none.
Private Function RefersOf(ByVal nm As Object) As String
    On Error Resume Next
    RefersOf = nm.RefersTo
    On Error GoTo 0
End Function

' A sheet's state as a sheet row words it.
Private Function StateWord(ByVal visibleAs As Long) As String
    If visibleAs = SHEET_VISIBLE Then
        StateWord = "visible"
    ElseIf visibleAs = SHEET_VERY_HIDDEN Then
        StateWord = "very-hidden"
    Else
        StateWord = "hidden"
    End If
End Function

' A name's key as a name row spells it: Rate, or the sheet and the name,
' Model!Local, for a name that belongs to a sheet. Excel spells the second
' with the sheet as Excel quotes it, and the key quotes it by the one rule
' every row is written by.
Private Function NameKeyOf(ByVal fullName As String) As String
    Dim bang As Long
    Dim sheetPart As String
    bang = InStrRev(fullName, "!")
    If bang = 0 Then
        NameKeyOf = fullName
        Exit Function
    End If
    sheetPart = Left$(fullName, bang - 1)
    If Len(sheetPart) >= 2 Then
        If Left$(sheetPart, 1) = "'" And Right$(sheetPart, 1) = "'" Then
            sheetPart = Replace(Mid$(sheetPart, 2, Len(sheetPart) - 2), "''", "'")
        End If
    End If
    NameKeyOf = VLA_Refers.RefersQuoteSheet(sheetPart) & "!" & Mid$(fullName, bang + 1)
End Function

' ---------------------------------------------------------------------
'  One sheet's cells
' ---------------------------------------------------------------------

' The used cells of a worksheet, read a band of rows at a time: two
' answers of Excel a band, the values and the formulas, and a cell asked
' for by itself only where a formula may fill several cells.
Private Function ReadCells(ByVal sh As Object) As Boolean
    Dim used As Object, band As Object
    Dim held As Variant, texts As Variant
    Dim firstRow As Long, firstCol As Long, rowCount As Long, colCount As Long
    Dim bandRows As Long, r0 As Long, n As Long, r As Long, c As Long
    Dim fills As Boolean
    Set used = sh.UsedRange
    firstRow = used.Row
    firstCol = used.Column
    rowCount = used.Rows.Count
    colCount = used.Columns.Count
    If CDbl(rowCount) * CDbl(colCount) > MOST_CELLS Then
        mWhyNot = "the used range of sheet " & sh.Name & " is " & CStr(rowCount) & " rows by " & _
                  CStr(colCount) & " columns, more than this reads"
        Exit Function
    End If
    fills = MayFill(used)
    bandRows = BAND_CELLS \ colCount
    If bandRows < 1 Then bandRows = 1
    r0 = 1
    Do While r0 <= rowCount
        n = bandRows
        If r0 + n - 1 > rowCount Then n = rowCount - r0 + 1
        Set band = sh.Range(sh.Cells(firstRow + r0 - 1, firstCol), _
                            sh.Cells(firstRow + r0 + n - 2, firstCol + colCount - 1))
        If n = 1 And colCount = 1 Then
            ' One cell answers a value, not a table of one.
            ReDim held(1 To 1, 1 To 1)
            ReDim texts(1 To 1, 1 To 1)
            held(1, 1) = band.Value2
            texts(1, 1) = band.Formula
        Else
            held = band.Value2
            texts = band.Formula
        End If
        For r = 1 To n
            For c = 1 To colCount
                If VarType(held(r, c)) <> vbEmpty Then
                    TakeCell sh, firstRow + r0 + r - 2, firstCol + c - 1, held(r, c), texts(r, c), fills
                ElseIf VarType(texts(r, c)) = vbString Then
                    If Len(texts(r, c)) > 0 Then
                        TakeCell sh, firstRow + r0 + r - 2, firstCol + c - 1, held(r, c), texts(r, c), fills
                    End If
                End If
            Next c
        Next r
        ' A cell the comparison did not take stops the reading: a cell
        ' left out would be a change that is never said.
        If Len(mWhyNot) > 0 Then Exit Function
        r0 = r0 + n
    Loop
    ReadCells = True
End Function

' Whether a formula of the range may fill several cells: one entered as an
' array, or one that spills. Excel answers False where none does, True
' where every cell is part of one and Null where some are; an Excel older
' than spilling has no word for it, and so none spills.
Private Function MayFill(ByVal used As Object) As Boolean
    Dim v As Variant
    v = used.HasArray
    If IsNull(v) Then
        MayFill = True
        Exit Function
    End If
    If CBool(v) Then
        MayFill = True
        Exit Function
    End If
    v = False
    On Error Resume Next
    v = used.HasSpill
    On Error GoTo 0
    If IsNull(v) Then
        MayFill = True
    Else
        MayFill = CBool(v)
    End If
End Function

' One cell handed over: what it holds, by the kind Excel answered, and its
' formula where its text is one. A cell the comparison does not take is
' said in mWhyNot, the first of them.
Private Sub TakeCell(ByVal sh As Object, ByVal rowNum As Long, ByVal colNum As Long, _
                     ByRef heldValue As Variant, ByRef heldText As Variant, ByVal fills As Boolean)
    Dim valueKind As Long
    Dim valueText As String, formulaText As String
    Dim numberValue As Double
    Select Case VarType(heldValue)
    Case vbEmpty
        valueKind = VLA_Diff.DIFF_NONE
    Case vbString
        valueKind = VLA_Diff.DIFF_TEXT
        valueText = heldValue
    Case vbBoolean
        valueKind = VLA_Diff.DIFF_BOOL
        If heldValue Then valueText = "true" Else valueText = "false"
    Case vbError
        valueKind = VLA_Diff.DIFF_ERROR
        valueText = ErrorWord(CLng(heldValue))
    Case Else
        ' A number: .Value2 answers a Double for a date and for money too.
        valueKind = VLA_Diff.DIFF_NUMBER
        numberValue = CDbl(heldValue)
        valueText = NumberText(numberValue)
    End Select
    If VarType(heldText) = vbString Then
        If Left$(heldText, 1) = "=" Then
            formulaText = heldText
            ' A text that begins with = is a text and no formula. Its value
            ' is then the very text, which a formula's value hardly ever
            ' is (=A1 where A1 holds the text =A1), so a cell of that kind
            ' alone is asked which of the two it is.
            If valueKind = VLA_Diff.DIFF_TEXT Then
                If valueText = formulaText Then
                    If Not CBool(sh.Cells(rowNum, colNum).HasFormula) Then formulaText = ""
                End If
            End If
        End If
    End If
    If Len(formulaText) > 0 And fills Then
        If Not IsFirstOfFill(sh.Cells(rowNum, colNum)) Then formulaText = ""
    End If
    If Not VLA_Diff.DiffCell(rowNum, colNum, valueKind, valueText, numberValue, formulaText) Then
        If Len(mWhyNot) = 0 Then
            mWhyNot = "the cell at row " & CStr(rowNum) & ", column " & CStr(colNum) & _
                      " of sheet " & sh.Name & " was not taken"
        End If
    End If
End Sub

' Whether a cell with a formula holds it itself: True for a formula of one
' cell and for the first cell of one that fills several, the top left of
' its array or of its spill.
Private Function IsFirstOfFill(ByVal cell As Object) As Boolean
    Dim home As Object
    Dim spilled As Variant
    IsFirstOfFill = True
    If CBool(cell.HasArray) Then
        Set home = cell.CurrentArray
        IsFirstOfFill = (home.Row = cell.Row And home.Column = cell.Column)
        Exit Function
    End If
    spilled = False
    On Error Resume Next
    spilled = cell.HasSpill
    If CBool(spilled) Then Set home = cell.SpillParent
    On Error GoTo 0
    If Not home Is Nothing Then
        IsFirstOfFill = (home.Row = cell.Row And home.Column = cell.Column)
    End If
End Function

' A number as a row prints it: VBA's own writing of a Double, which is
' fifteen digits with a period whatever the machine's settings, with the 0
' before the period that VBA leaves out.
Private Function NumberText(ByVal x As Double) As String
    Dim s As String
    s = Trim$(Str$(x))
    If Left$(s, 1) = "." Then
        s = "0" & s
    ElseIf Left$(s, 2) = "-." Then
        s = "-0" & Mid$(s, 2)
    End If
    NumberText = s
End Function

' An error's text by the number Excel gives it.
Private Function ErrorWord(ByVal errorNumber As Long) As String
    Select Case errorNumber
    Case 2000
        ErrorWord = "#NULL!"
    Case 2007
        ErrorWord = "#DIV/0!"
    Case 2015
        ErrorWord = "#VALUE!"
    Case 2023
        ErrorWord = "#REF!"
    Case 2029
        ErrorWord = "#NAME?"
    Case 2036
        ErrorWord = "#NUM!"
    Case 2042
        ErrorWord = "#N/A"
    Case 2043
        ErrorWord = "#GETTING_DATA"
    Case 2045
        ErrorWord = "#SPILL!"
    Case 2046
        ErrorWord = "#CONNECT!"
    Case 2047
        ErrorWord = "#BLOCKED!"
    Case 2048
        ErrorWord = "#UNKNOWN!"
    Case 2049
        ErrorWord = "#FIELD!"
    Case 2050
        ErrorWord = "#CALC!"
    Case Else
        ErrorWord = "#ERROR-" & CStr(errorNumber)
    End Select
End Function
