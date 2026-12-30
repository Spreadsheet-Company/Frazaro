Attribute VB_Name = "VLA_Tests_Diff"
Option Explicit
Public Const VLA_TESTS_DIFF_VERSION As String = "AXM.11"
' AXM.11, step 2: THE LIST HELD TOO. VLA_DiffList.bas says the comparison's
' rows as the list a person reads. Every case of the file is now also said
' as a list, which must tell each row once (ListFault), five of the cases
' are held to their lists line by line (ListPinned), and DiffTestList
' holds what no case of the file has: every kind of sentence, a column of
' like edits said once, a part that stops at its most, a numeral written
' out, and the words a cell shows a number in.
' SEC.35: a formula in a cell of any open workbook can call a public
' Function of a module by its name, and this module is in the development
' workbook whenever that is open. Its entries that a cell could call and
' that do more than answer from their arguments ask
' VLA_Provenance.VlaClosedToCells first: VlaDiffSelfTest,
' DiffTestLeftovers, VlaDiffOpen, DiffTestNumbers and DiffTestCases.
' DiffTestLeftovers, which VlaDiffSelfTest runs after the cases, holds
' that a comparison that has run takes no further cell and keeps none of
' the numbers its cells were given; the verdict's line names it.
' AXM.11: THE ADD-IN'S COMPARISON HELD TO THE DOOR'S (dev only; not in the
' add-in). VLA_Diff.bas and VLA_Align.bas are core/src/reflect/diff.rs and
' align.rs written again, and two writings of one rule drift unless
' something holds them together. What holds them is a file the core
' writes, scripts/reflect/diff_cases.txt: pairs of workbooks as the door's
' reader read them, cell by cell, and under each pair the rows and the
' counts the door answered, twice, with rows and columns looked for and
' with every cell compared at its own address. DiffTestCases hands each
' pair to VLA_Diff and requires the same rows in the same order. The core
' holds the file to its own answer (the_cases_the_add_in_is_held_to_are_
' reproduced), so a rule changed on either side alone stops one of the
' two.
'
' In Excel:   ? VlaDiffSelfTest()
' which prints what failed and ends on a line that says PASS or FAIL. A
' longer file of cases, which the core writes when asked for one
' (FRAZARO_DIFF_CASES, diff_cases.rs), is run by its path:
'             ? VlaDiffSelfTest("C:\cases\longer.txt")
' DiffTestNumbers and DiffTestCases are pure, so the same two run outside
' Excel too, wherever the cases' text is handed to them.
'
' Two workbooks that are open in Excel are compared by their names:
'   ? VlaDiffOpen("ledger.xlsx", "ledger_rows.xlsx")
' prints the rows and answers what was counted. A third argument is a file
' to write the rows to, where there are too many to read in the window or
' a file of the door's is to be held beside them,
'   ? VlaDiffOpen("ledger.xlsx", "ledger_rows.xlsx", "C:\work\rows.vla")
' and a fourth, True, compares every cell at its own address and looks for
' no row or column. The Immediate window answers for the project that is
' selected in the editor, and a workbook just opened can take the
' selection: click into a module of this workbook before the command, or
' the answer is Sub or Function not defined.
'
' The file's lines, their fields parted by tabs, every character outside
' plain ASCII, and the backslash, written \uXXXX by its UTF-16 unit:
'   case <n> <title>
'   book old | book new
'   sheet <state> <cells> <name>
'   c <row> <column> <kind> <text> <bits> <formula>
'       kind n a number (bits its 64 bits in hexadecimal), u a number no
'       Double holds, t a text, b true or false, e an error, d a date,
'       - no value; the formula from its = on, or -
'   name <key> <refers to>
'   table <name> <place>
'   rows <count> <the counts>         and then that many rows
'   by-address <count> <the counts>   and then that many rows

' How many failures a report spells out before it only counts them.
Private Const SPELLED As Long = 12

' 2 ^ (i - 1074) for i = 0 To 2097, each exact.
Private mTwo() As Double
Private mTwoReady As Boolean

' Runs both tests and prints what they found; the verdict comes back and
' is the last line printed. With no path the cases are the repository's,
' beside the workbook this module is in.
Public Function VlaDiffSelfTest(Optional ByVal casesPath As String = "") As String
    VLA_Provenance.VlaClosedToCells "VlaDiffSelfTest"
    Dim findings As String, casesText As String, verdict As String
    Dim failures As Long, cases As Long
    Dim sep As String
    If Len(casesPath) = 0 Then
        sep = Application.PathSeparator
        casesPath = ThisWorkbook.Path & sep & "scripts" & sep & "reflect" & sep & "diff_cases.txt"
    End If
    Debug.Print "===== VLA DIFF SELF-TEST ====="
    failures = DiffTestNumbers(findings)
    If Len(Dir$(casesPath)) > 0 Then
        casesText = VLA_Loader.VlaReadFile(casesPath)
        failures = failures + DiffTestCases(casesText, findings, cases)
    End If
    failures = failures + DiffTestLeftovers(findings)
    failures = failures + DiffTestList(findings)
    If Len(findings) > 0 Then Debug.Print findings
    If cases = 0 Then
        verdict = "FAIL: no case was read from " & casesPath
    ElseIf failures = 0 Then
        verdict = "PASS: " & CStr(cases) & " cases, each compared twice and said as a list, the numbers' vectors, " & _
                  "what a comparison leaves, and the list's sentences"
    Else
        verdict = "FAIL: " & CStr(failures) & " failed of " & CStr(cases) & " cases, the numbers' vectors, " & _
                  "what a comparison leaves and the list's sentences"
    End If
    Debug.Print verdict
    VlaDiffSelfTest = verdict
End Function

' ---------------------------------------------------------------------
'  What a comparison leaves behind (SEC.35)
' ---------------------------------------------------------------------

' A comparison that has run takes no further cell, and keeps none of the
' numbers its cells were given. VLA_Diff.DiffCell and VLA_Align's
' AlignIdOfText stay open to whoever can name them, a formula in a cell
' included, and neither may answer anything about the two workbooks
' compared: the first says whether it took a cell, the second whether it
' has met a content before. How many of the three failed, each said in
' findings.
Public Function DiffTestLeftovers(ByRef findings As String) As Long
    VLA_Provenance.VlaClosedToCells "DiffTestLeftovers"
    Dim failures As Long
    ' Two cells a person changed, so that the comparison looks for rows
    ' that moved and gives every cell's content a number: with one, it
    ' gives none, and the third test below would hold whatever was kept.
    VLA_Diff.DiffBegin
    VLA_Diff.DiffSheet 0, "Sheet1", "visible"
    VLA_Diff.DiffCell 1, 1, VLA_Diff.DIFF_TEXT, "north", 0#, ""
    VLA_Diff.DiffCell 2, 1, VLA_Diff.DIFF_NUMBER, "61", 61#, ""
    VLA_Diff.DiffCell 3, 1, VLA_Diff.DIFF_TEXT, "east", 0#, ""
    VLA_Diff.DiffSheet 1, "Sheet1", "visible"
    VLA_Diff.DiffCell 1, 1, VLA_Diff.DIFF_TEXT, "south", 0#, ""
    VLA_Diff.DiffCell 2, 1, VLA_Diff.DIFF_NUMBER, "61", 61#, ""
    VLA_Diff.DiffCell 3, 1, VLA_Diff.DIFF_TEXT, "west", 0#, ""
    If VLA_Diff.DiffRun(False) <> 2 Then
        failures = failures + 1
        findings = findings & "FAIL what a comparison leaves: its two changed cells were not told as two rows" & vbCrLf
    End If
    If VLA_Diff.DiffCell(4, 1, VLA_Diff.DIFF_NUMBER, "7", 7#, "") Then
        failures = failures + 1
        findings = findings & "FAIL what a comparison leaves: it took a cell after it had run" & vbCrLf
    End If
    If VLA_Align.AlignIdOfText(3, """freight""") <> 1 Then
        failures = failures + 1
        findings = findings & "FAIL what a comparison leaves: the numbers of its cells were still kept" & vbCrLf
    End If
    VLA_Align.AlignBegin
    VLA_Diff.DiffBegin
    DiffTestLeftovers = failures
End Function

' ---------------------------------------------------------------------
'  Two open workbooks by their names
' ---------------------------------------------------------------------

' Two open workbooks by their names, as their windows' titles spell them,
' read by VLA_DiffHost and compared. The rows are printed, or written to
' outPath where one is given, each line ending as a text file's does;
' what was counted comes back, or FAIL and why. It is here and not beside
' the reader because the add-in ships the reader, and a public Function
' of a shipped module can be typed into a cell: one that took a file's
' path would write wherever a cell told it to.
Public Function VlaDiffOpen(ByVal oldName As String, ByVal newName As String, _
                            Optional ByVal outPath As String = "", _
                            Optional ByVal byAddress As Boolean = False) As String
    VLA_Provenance.VlaClosedToCells "VlaDiffOpen"
    Dim oldBook As Object, newBook As Object
    Dim answer As String, whyNot As String
    Dim b() As Byte
    Dim i As Long, n As Long
    Set oldBook = BookNamed(oldName)
    Set newBook = BookNamed(newName)
    If oldBook Is Nothing Then
        VlaDiffOpen = NotOpen(oldName)
        Exit Function
    End If
    If newBook Is Nothing Then
        VlaDiffOpen = NotOpen(newName)
        Exit Function
    End If
    answer = VLA_DiffHost.VlaDiffWorkbooks(oldBook, newBook, byAddress)
    whyNot = VLA_DiffHost.VlaDiffWhyNot()
    If Len(whyNot) > 0 Then
        VlaDiffOpen = "FAIL: " & whyNot
        Exit Function
    End If
    If Len(outPath) > 0 Then
        n = VLA_Loader.VlaUtf8Encode(Replace(answer, vbLf, vbCrLf), b)
        VLA_Loader.VlaWriteFileBytes outPath, b, n
    Else
        For i = 1 To VLA_Diff.DiffRows()
            Debug.Print VLA_Diff.DiffRow(i)
        Next i
    End If
    VlaDiffOpen = VLA_Diff.DiffTally()
End Function

' What is answered where no open workbook has the name. A workbook that
' Excel shows in Protected View is not among the open workbooks until its
' Enable Editing is chosen, which is the likeliest reason for a name that
' is on the screen and not found.
Private Function NotOpen(ByVal bookName As String) As String
    NotOpen = "FAIL: no open workbook is named " & bookName & _
              " (one shown in Protected View is not open yet: choose Enable Editing first)"
End Function

' The open workbook of that name, or Nothing.
Private Function BookNamed(ByVal bookName As String) As Object
    Dim book As Object
    For Each book In Application.Workbooks
        If StrComp(book.Name, bookName, vbTextCompare) = 0 Then
            Set BookNamed = book
            Exit Function
        End If
    Next book
End Function

' ---------------------------------------------------------------------
'  The number standing for what a cell holds
' ---------------------------------------------------------------------

' The vectors the core pins too (align.rs and diff.rs, their tests): the
' number is written out in both languages, and these are its values. How
' many failed comes back, each a line of the findings.
Public Function DiffTestNumbers(ByRef findings As String) As Long
    VLA_Provenance.VlaClosedToCells "DiffTestNumbers"
    Dim failures As Long, i As Long
    Dim smallest As Double, largest As Double
    VLA_Align.AlignBegin
    ' A kind's word and then a text's units.
    NumberIs failures, findings, "a formula's skeleton", _
        VLA_Align.AlignIdOfText(0, "=SUM(" & ChrW$(0) & ")"), "1AEBAE7370E49B8F"
    NumberIs failures, findings, "a formula, its references left out", _
        VLA_Align.AlignIdOfText(0, VLA_Align.AlignSkeleton("=SUM(A1:B2)")), "1AEBAE7370E49B8F"
    NumberIs failures, findings, "a text", _
        VLA_Align.AlignIdOfText(3, """freight"""), "884723B3E58190C9"
    NumberIs failures, findings, "true", _
        VLA_Align.AlignIdOfText(3, "true"), "EB2FBED78411BDE5"
    NumberIs failures, findings, "a text beyond ASCII and beyond 65,536", _
        VLA_Align.AlignIdOfText(3, """caf" & ChrW$(233) & " " & ChrW$(55357) & ChrW$(56832) & """"), _
        "3D8959C99EFEAB97"
    ' A number's 64 bits, the highest 16 first.
    NumberIs failures, findings, "0", VLA_Align.AlignIdOfNumber(0#), "F300E6C75B7ABED0"
    NumberIs failures, findings, "0 below zero", VLA_Align.AlignIdOfNumber(0# * -1#), "F300E6C75B7ABED0"
    NumberIs failures, findings, "61", VLA_Align.AlignIdOfNumber(61#), "21D252D575D20574"
    NumberIs failures, findings, "0.1", VLA_Align.AlignIdOfNumber(0.1), "561DC750F39639E2"
    NumberIs failures, findings, "-1234.5678", VLA_Align.AlignIdOfNumber(-1234.5678), "9EE66354BB87BDED"
    ' The smallest number above 0 and the largest of all, each made by
    ' halving and doubling, which are exact: a literal that long is not
    ' kept as it is typed.
    smallest = 1#
    For i = 1 To 1074
        smallest = smallest / 2#
    Next i
    NumberIs failures, findings, "the smallest number above 0", _
        VLA_Align.AlignIdOfNumber(smallest), "5D1DC3E8089E458F"
    largest = 1#
    For i = 1 To 52
        largest = largest / 2#
    Next i
    largest = 2# - largest
    For i = 1 To 1023
        largest = largest * 2#
    Next i
    NumberIs failures, findings, "the largest number", _
        VLA_Align.AlignIdOfNumber(largest), "1A488BAE62811B9D"
    DiffTestNumbers = failures
End Function

Private Sub NumberIs(ByRef failures As Long, ByRef findings As String, ByVal what As String, _
                     ByVal id As Long, ByVal want As String)
    Dim got As String
    got = VLA_Align.AlignNumberHex(id)
    If got <> want Then
        failures = failures + 1
        findings = findings & "FAIL the number of " & what & ": got " & got & ", wanted " & want & vbCrLf
    End If
End Sub

' ---------------------------------------------------------------------
'  The cases
' ---------------------------------------------------------------------

' Hands every case of the file's text to VLA_Diff and requires the door's
' rows and counts, in both ways of comparing. How many cases failed comes
' back, the first few spelled out in the report, and how many were read
' in cases.
Public Function DiffTestCases(ByVal casesText As String, ByRef findings As String, ByRef cases As Long) As Long
    VLA_Provenance.VlaClosedToCells "DiffTestCases"
    Dim lines() As String, f() As String
    Dim i As Long, n As Long, side As Long, failures As Long, wanted As Long, k As Long
    Dim title As String, why As String, word As String
    Dim failed As Boolean
    Dim caseNumber As Long
    cases = 0
    lines = Split(Replace(casesText, vbCr, ""), vbLf)
    n = UBound(lines)
    If n < 1 Then Exit Function
    If lines(0) <> "frazaro-diff-cases 1" Then
        findings = findings & "FAIL the cases' first line is not frazaro-diff-cases 1" & vbCrLf
        DiffTestCases = 1
        Exit Function
    End If
    i = 1
    Do While i <= n
        If Len(lines(i)) = 0 Then
            i = i + 1
        Else
            f = Split(lines(i), vbTab)
            word = f(0)
            i = i + 1
            If UBound(f) < FieldsOf(word) Then
                Fail failed, failures, findings, title, "a line with too few fields: " & lines(i - 1)
            ElseIf word = "case" Then
                If failed Then failures = failures + 1
                failed = False
                cases = cases + 1
                title = f(1) & " " & Plain(f(2))
                caseNumber = CLng(f(1))
                VLA_Diff.DiffBegin
            ElseIf word = "book" Then
                If f(1) = "new" Then side = 1 Else side = 0
            ElseIf word = "sheet" Then
                If Not VLA_Diff.DiffSheet(side, Plain(f(3)), f(1)) Then
                    Fail failed, failures, findings, title, "a sheet was not taken: " & f(3)
                End If
            ElseIf word = "c" Then
                If Not CellGiven(f) Then
                    Fail failed, failures, findings, title, "a cell was not taken: row " & f(1) & " column " & f(2)
                End If
            ElseIf word = "name" Then
                VLA_Diff.DiffName side, Plain(f(1)), Plain(f(2))
            ElseIf word = "table" Then
                VLA_Diff.DiffTable side, Plain(f(1)), Plain(f(2))
            ElseIf word = "rows" Or word = "by-address" Then
                wanted = CLng(f(1))
                VLA_Diff.DiffRun (word = "by-address")
                why = ""
                If VLA_Diff.DiffRows() <> wanted Then
                    why = "got " & CStr(VLA_Diff.DiffRows()) & " rows, wanted " & CStr(wanted)
                End If
                If VLA_Diff.DiffTally() <> f(2) Then
                    If Len(why) > 0 Then why = why & "; "
                    why = why & "counted " & VLA_Diff.DiffTally() & ", wanted " & f(2)
                End If
                For k = 1 To wanted
                    If i + k - 1 <= n Then
                        If Len(why) = 0 Then
                            If VLA_Diff.DiffRow(k) <> Plain(lines(i + k - 1)) Then
                                why = "row " & CStr(k) & " is " & Shown(VLA_Diff.DiffRow(k)) & _
                                      ", wanted " & lines(i + k - 1)
                            End If
                        ElseIf InStr(1, why, "first row that differs", vbBinaryCompare) = 0 Then
                            If VLA_Diff.DiffRow(k) <> Plain(lines(i + k - 1)) Then
                                why = why & "; the first row that differs is " & CStr(k) & ", " & _
                                      Shown(VLA_Diff.DiffRow(k)) & ", wanted " & lines(i + k - 1)
                            End If
                        End If
                    End If
                Next k
                i = i + wanted
                ' AXM.11, step 2: the list a person reads is made of these
                ' rows, and must say every one of them once.
                If Len(why) = 0 Then why = ListFault()
                If Len(why) = 0 And word = "rows" Then why = ListPinned(caseNumber)
                If Len(why) > 0 Then Fail failed, failures, findings, title, word & ": " & why
            Else
                Fail failed, failures, findings, title, "a line this does not read: " & lines(i - 1)
            End If
        End If
    Loop
    If failed Then failures = failures + 1
    If failures > SPELLED Then
        findings = findings & "and " & CStr(failures - SPELLED) & " more cases failed" & vbCrLf
    End If
    DiffTestCases = failures
End Function

' The last field a line of this word must have, counted from 0; a word
' the file does not use needs none and is said by its reader.
Private Function FieldsOf(ByVal word As String) As Long
    Select Case word
    Case "case", "name", "table", "rows", "by-address"
        FieldsOf = 2
    Case "book"
        FieldsOf = 1
    Case "sheet"
        FieldsOf = 3
    Case "c"
        FieldsOf = 6
    End Select
End Function

' One thing wrong with a case, said once a case in the report's first few.
Private Sub Fail(ByRef failed As Boolean, ByVal failuresBefore As Long, ByRef findings As String, _
                 ByVal title As String, ByVal why As String)
    If Not failed Then
        If failuresBefore < SPELLED Then findings = findings & "FAIL case " & title & ": " & why & vbCrLf
    End If
    failed = True
End Sub

' One cell line handed to VLA_Diff.
Private Function CellGiven(ByRef f() As String) As Boolean
    Dim valueKind As Long
    Dim numberValue As Double
    Dim formulaText As String
    Select Case f(3)
    Case "-"
        valueKind = VLA_Diff.DIFF_NONE
    Case "n"
        valueKind = VLA_Diff.DIFF_NUMBER
        numberValue = DoubleOfBits(f(5))
    Case "u"
        valueKind = VLA_Diff.DIFF_UNREAD
    Case "t"
        valueKind = VLA_Diff.DIFF_TEXT
    Case "b"
        valueKind = VLA_Diff.DIFF_BOOL
    Case "e"
        valueKind = VLA_Diff.DIFF_ERROR
    Case "d"
        valueKind = VLA_Diff.DIFF_DATE
    Case Else
        Exit Function
    End Select
    If f(6) <> "-" Then formulaText = Plain(f(6))
    CellGiven = VLA_Diff.DiffCell(CLng(f(1)), CLng(f(2)), valueKind, Plain(f(4)), numberValue, formulaText)
End Function

' A text of the file as it was: each \uXXXX the unit it names.
Private Function Plain(ByVal s As String) As String
    Dim p As Long, start As Long
    Dim out As String
    p = InStr(1, s, "\", vbBinaryCompare)
    If p = 0 Then
        Plain = s
        Exit Function
    End If
    start = 1
    Do While p > 0
        out = out & Mid$(s, start, p - start) & ChrW$(HexNumber(Mid$(s, p + 2, 4)))
        start = p + 6
        p = InStr(start, s, "\", vbBinaryCompare)
    Loop
    Plain = out & Mid$(s, start)
End Function

' A text as the file would write it, for a report: plain ASCII as it is.
Private Function Shown(ByVal s As String) As String
    Dim i As Long, unit As Long
    Dim out As String
    For i = 1 To Len(s)
        unit = AscW(Mid$(s, i, 1))
        If unit < 0 Then unit = unit + 65536
        If unit >= 32 And unit < 127 And unit <> 92 Then
            out = out & ChrW$(unit)
        Else
            out = out & "\u" & Right$("000" & Hex$(unit), 4)
        End If
    Next i
    Shown = out
End Function

' Hexadecimal digits as a number, as a Double since eight of them pass a
' Long; no digit is read by a conversion, whose sign is not the same
' everywhere.
Private Function HexNumber(ByVal digits As String) As Double
    Dim i As Long, d As Long
    Dim v As Double
    For i = 1 To Len(digits)
        d = InStr(1, "0123456789ABCDEF", Mid$(digits, i, 1), vbBinaryCompare) - 1
        If d < 0 Then d = 0
        v = v * 16# + d
    Next i
    HexNumber = v
End Function

' The Double whose 64 bits are the sixteen hexadecimal digits, made by
' multiplying and dividing by powers of two alone, which are exact. The
' file writes no number that is not finite, and one comes back 0.
Private Function DoubleOfBits(ByVal bits As String) As Double
    Dim head As Long, biased As Long, i As Long
    Dim fraction As Double, x As Double, p As Double
    If Len(bits) <> 16 Then Exit Function
    If Not mTwoReady Then
        ReDim mTwo(0 To 2097)
        p = 1#
        For i = 1074 To 2097
            mTwo(i) = p
            If i < 2097 Then p = p * 2#
        Next i
        p = 1#
        For i = 1073 To 0 Step -1
            p = p / 2#
            mTwo(i) = p
        Next i
        mTwoReady = True
    End If
    head = HexNumber(Left$(bits, 3))
    biased = head And 2047
    If biased = 2047 Then Exit Function
    fraction = HexNumber(Mid$(bits, 4))
    If biased = 0 Then
        x = fraction * mTwo(0)
    Else
        ' mTwo(1126) is 2 ^ 52, written so since a numeral of sixteen
        ' digits is not kept as it is typed.
        x = (1# + fraction / mTwo(1126)) * mTwo(biased + 51)
    End If
    If head >= 2048 Then x = -x
    DoubleOfBits = x
End Function

' ---------------------------------------------------------------------
'  The list a person reads (AXM.11, step 2)
' ---------------------------------------------------------------------

' What must hold of the list VLA_DiffList makes of the rows the last run
' kept, whatever the rows are: its three parts are told every row between
' them, once; every line says something, on one line; the list begins
' with a heading; a changed cell's line names the cell's own place in the
' newer workbook; a line with a place names its sheet; and a list that
' keeps one line a part still counts every change. Empty, or the first
' thing that does not hold. The list is let go again.
Private Function ListFault() As String
    Dim lineCount As Long, i As Long, n As Long, what As Long, part As Long, level As Long
    Dim doneCount As Long, errorCount As Long, movedCount As Long, comparedCount As Long
    Dim side As Long, rowAt As Long, colAt As Long, cellLines As Long, cellRows As Long
    Dim words As String, sheetName As String, place As String, linkTo As String, why As String
    n = VLA_Diff.DiffRows()
    For i = 1 To n
        If VLA_Diff.DiffRowKind(i) = VLA_Diff.DIFF_CHANGED Then
            If VLA_Diff.DiffRowAtRow(i) > 0 Then cellRows = cellRows + 1
        End If
    Next i
    VLA_DiffList.DiffListBuild 1000000, lineCount
    VLA_DiffList.DiffListCounts doneCount, errorCount, movedCount, comparedCount
    If doneCount + errorCount + movedCount <> n Then
        why = "the list was told " & CStr(doneCount + errorCount + movedCount) & " changes of " & CStr(n) & " rows"
    ElseIf (lineCount = 0) <> (n = 0) Then
        why = "the list has " & CStr(lineCount) & " lines of " & CStr(n) & " rows"
    End If
    i = 1
    Do While i <= lineCount And Len(why) = 0
        VLA_DiffList.DiffListLine i, what, part, level, words
        VLA_DiffList.DiffListPlace i, sheetName, place, side, linkTo, rowAt, colAt
        If what < VLA_DiffList.LINE_HEADING Or what > VLA_DiffList.LINE_NOTE Then
            why = "line " & CStr(i) & " of the list is of no kind"
        ElseIf part < VLA_DiffList.LIST_DONE Or part > VLA_DiffList.LIST_MOVED Then
            why = "line " & CStr(i) & " of the list is in no part"
        ElseIf Len(words) = 0 Then
            why = "line " & CStr(i) & " of the list says nothing"
        ElseIf InStr(1, words, vbCr, vbBinaryCompare) > 0 Or InStr(1, words, vbLf, vbBinaryCompare) > 0 Then
            why = "line " & CStr(i) & " of the list runs over a line: " & Shown(words)
        ElseIf level <> 0 And level <> 1 Then
            why = "line " & CStr(i) & " of the list stands at level " & CStr(level)
        ElseIf i = 1 And (what <> VLA_DiffList.LINE_HEADING Or level <> 0) Then
            why = "the list does not begin with a heading"
        ElseIf side <> VLA_DiffList.LIST_NO_PLACE And (Len(sheetName) = 0 Or Len(linkTo) = 0) Then
            why = "line " & CStr(i) & " of the list has a place and no sheet: " & Shown(words)
        ElseIf rowAt > 0 Then
            cellLines = cellLines + 1
            If place <> VLA_Refers.RefersColumnLetters(colAt) & CStr(rowAt) Then
                why = "line " & CStr(i) & " of the list names " & place & " for row " & CStr(rowAt) & _
                      ", column " & CStr(colAt)
            ElseIf side <> VLA_DiffList.LIST_IN_NEWER Then
                why = "line " & CStr(i) & " of the list names a cell outside the newer workbook"
            End If
        End If
        i = i + 1
    Loop
    If Len(why) = 0 And cellLines <> cellRows Then
        why = "the list has " & CStr(cellLines) & " lines of cells for " & CStr(cellRows) & " rows of them"
    End If
    If Len(why) = 0 Then
        VLA_DiffList.DiffListBuild 1, lineCount
        VLA_DiffList.DiffListCounts doneCount, errorCount, movedCount, comparedCount
        If doneCount + errorCount + movedCount <> n Then
            why = "a list of one line a part was told " & CStr(doneCount + errorCount + movedCount) & _
                  " changes of " & CStr(n) & " rows"
        ElseIf lineCount > 10 Then
            why = "a list of one line a part has " & CStr(lineCount) & " lines"
        End If
    End If
    VLA_DiffList.DiffListEmpty
    ListFault = why
End Function

' A case's list held line by line, for the cases ListWanted knows. Empty
' where the case is none of them or its list is as wanted, else the first
' line that is not.
Private Function ListPinned(ByVal caseNumber As Long) As String
    Dim wanted As String
    wanted = ListWanted(caseNumber)
    If Len(wanted) = 0 Then Exit Function
    ListPinned = ListDiffers(wanted, 1000000)
End Function

' The list of the rows the last run kept, each part keeping at most
' `most` lines, held to the lines wanted, and let go. Empty, or the first
' line that differs.
Private Function ListDiffers(ByVal wanted As String, ByVal most As Long) As String
    Dim want() As String
    Dim lineCount As Long, i As Long
    Dim got As String, why As String
    want = Split(wanted, vbLf)
    VLA_DiffList.DiffListBuild most, lineCount
    i = 1
    Do While i <= lineCount And Len(why) = 0
        got = ListLineShown(i)
        If i - 1 > UBound(want) Then
            why = "the list has a line more than wanted: " & got
        ElseIf got <> want(i - 1) Then
            why = "line " & CStr(i) & " of the list is " & got & ", wanted " & want(i - 1)
        End If
        i = i + 1
    Loop
    If Len(why) = 0 And lineCount <= UBound(want) Then
        why = "the list ends before the line wanted: " & want(lineCount)
    End If
    VLA_DiffList.DiffListEmpty
    ListDiffers = why
End Function

' One line of the list as ListWanted holds it: its level, the workbook
' its place is in (- none, o the older, n the newer), its place and its
' words, parted by bars, and written as the cases' file writes a text.
Private Function ListLineShown(ByVal i As Long) As String
    Dim what As Long, part As Long, level As Long, side As Long, rowAt As Long, colAt As Long
    Dim words As String, sheetName As String, place As String, linkTo As String, whose As String
    VLA_DiffList.DiffListLine i, what, part, level, words
    VLA_DiffList.DiffListPlace i, sheetName, place, side, linkTo, rowAt, colAt
    If side = VLA_DiffList.LIST_IN_OLDER Then
        whose = "o"
    ElseIf side = VLA_DiffList.LIST_IN_NEWER Then
        whose = "n"
    Else
        whose = "-"
    End If
    ListLineShown = Shown(CStr(level) & "|" & whose & "|" & place & "|" & words)
End Function

' The lists wanted, written by the harness that ran them and read before
' they were kept: of twelve of the file's cases by their numbers; of
' DiffTestList's two workbooks whole (0) and with two lines kept a part
' (-1), and their count's line (-3); and of a sheet with two columns put
' in (-4) and taken out (-5). Empty for any other number.
Private Function ListWanted(ByVal caseNumber As Long) As String
    Dim t As String, movedNote As String
    movedNote = "These formulas are the same in both versions, and only their values moved. A" & _
                " formula that reads the date, a random number, or another workbook moves by itself."
    Select Case caseNumber
    Case 2
        t = t & "0|-||What was done (1)" & vbLf
        t = t & "0|n|B2|Put 5 in cell Ledger!B2." & vbLf
        t = t & "0|-||What moved because of it (2)" & vbLf
        t = t & "0|-||" & movedNote & vbLf
        t = t & "1|n|C2|Cell Ledger!C2 went from 8 to 10." & vbLf
        t = t & "1|n|C6|Cell Ledger!C6 went from 44 to 46." & vbLf
    Case 3
        t = t & "0|-||What was done (4)" & vbLf
        t = t & "0|n|4:4|Insert a row above row 4 of sheet Ledger." & vbLf
        t = t & "1|n|A4|Put ""belt"" in cell Ledger!A4." & vbLf
        t = t & "1|n|B4|Put 5 in cell Ledger!B4." & vbLf
        t = t & "1|n|C4|Put the formula ""=B4*2"" in cell Ledger!C4." & vbLf
        t = t & "0|-||What moved because of it (1)" & vbLf
        t = t & "0|-||" & movedNote & vbLf
        t = t & "1|n|C7|Cell Ledger!C7 went from 44 to 54." & vbLf
    Case 5
        t = t & "0|-||What was done (1)" & vbLf
        t = t & "0|o|3:3|Delete row 3 of sheet Ledger. That is its number in the older version." & vbLf
        t = t & "0|-||Errors that appeared (1)" & vbLf
        t = t & "0|n|C5|Cell Ledger!C5 now shows #REF!. Its formula lost what it referred to." & vbLf
    Case 10
        t = t & "0|-||What was done (3)" & vbLf
        t = t & "0|o|3:3|Delete row 3 of sheet Ledger. That is its number in the older version." & vbLf
        t = t & "0|o|5:5|Delete row 5 of sheet Ledger. That is its number in the older version." & vbLf
        t = t & "0|o|C:C|Delete column C of sheet Ledger. That is its letter in the older version." & vbLf
        t = t & "0|-||What moved because of it (1)" & vbLf
        t = t & "0|-||" & movedNote & vbLf
        t = t & "1|n|C5|Cell Ledger!C5 went from 60 to 38." & vbLf
    Case 12
        t = t & "0|-||What was done (7)" & vbLf
        t = t & "0|n|D1|Put 0.10000000000000002 in cell Kinds!D1." & vbLf
        t = t & "0|n|F1|Put ""5"" in cell Kinds!F1." & vbLf
        t = t & "0|n|G1|Put ""true"" in cell Kinds!G1." & vbLf
        t = t & "0|n|H1|Cell Kinds!H1 now holds #DIV/0!." & vbLf
        t = t & "0|n|I1|Clear cell Kinds!I1." & vbLf
        t = t & "0|n|J1|Put the date 2024-02-01 in cell Kinds!J1." & vbLf
        t = t & "0|n|L1|Put 2 in cell Kinds!L1." & vbLf
        t = t & "0|-||What moved because of it (1)" & vbLf
        t = t & "0|-||" & movedNote & vbLf
        t = t & "1|n|K1|Cell Kinds!K1 went from 2 to nothing." & vbLf
    Case 13
        t = t & "0|-||What moved (1)" & vbLf
        t = t & "0|-||" & movedNote & vbLf
        t = t & "1|n|B1|Cell Calc!B1 went from 10 to 11." & vbLf
    Case 16
        t = t & "0|-||What was done (11)" & vbLf
        t = t & "0|o||Delete sheet ""Gone""." & vbLf
        t = t & "0|n||Add a sheet called ""Added""." & vbLf
        t = t & "0|n||Add a sheet called ""It's""." & vbLf
        t = t & "0|n||Sheet ""Q4 Plan"" went from very hidden to visible." & vbLf
        t = t & "0|n||Hide sheet ""Shy""." & vbLf
        t = t & "0|-||The name model!Local now refers to Model!$A$2. It referred to Model!$A$1." & vbLf
        t = t & "0|-||The name New is new. It refers to 2." & vbLf
        t = t & "0|-||The name Old is gone. It referred to 1." & vbLf
        t = t & "0|-||The name RATE now refers to Model!$B$3. It referred to Model!$B$2." & vbLf
        t = t & "0|-||The Table sales now covers model!A1:B3. It covered Model!A1:B2." & vbLf
        t = t & "0|-||The name \u00E9t\u00E9 is new. It refers to 3." & vbLf
        t = t & "0|-||What moved because of it (1)" & vbLf
        t = t & "0|-||" & movedNote & vbLf
        t = t & "1|n|B2|Cell model!B2 went from 4 to 5." & vbLf
    Case 17
        t = t & "0|-||What was done (6)" & vbLf
        t = t & "0|n|A1|Put ""say """"bye"""""" in cell Texts!A1." & vbLf
        t = t & "0|n|B1|Put ""back\u005C\u005Cslash"" in cell Texts!B1." & vbLf
        t = t & "0|n|A2|Put a text of 10 characters in cell Texts!A2." & vbLf
        t = t & "0|n|B2|Put ""a\u0009tab "" in cell Texts!B2." & vbLf
        t = t & "0|n|A3|Put ""caf\u00E9 \u65E5\u672C \uD83D\uDE01"" in cell Texts!A3." & vbLf
        t = t & "0|n|B3|Put ""kept"" in cell Texts!B3." & vbLf
    Case 27
        t = t & "0|-||What was done (10)" & vbLf
        t = t & "0|o|3:5|Delete rows 3 through 5 of sheet Once. Those are their numbers in the older version." & vbLf
        t = t & "0|n|2:3|Insert 2 rows at row 2 of sheet Once." & vbLf
        t = t & "1|n|A2|Put ""q1"" in cell Once!A2." & vbLf
        t = t & "1|n|B2|Put 7 in cell Once!B2." & vbLf
        t = t & "1|n|A3|Put ""d"" in cell Once!A3." & vbLf
        t = t & "1|n|B3|Put 1 in cell Once!B3." & vbLf
        t = t & "0|n|E4|Put ""z"" in cell Once!E4." & vbLf
    Case 32
        t = t & "0|-||What was done (11)" & vbLf
        t = t & "0|o|8:8|Delete row 8 of sheet Ledger. That is its number in the older version." & vbLf
        t = t & "0|n|6:7|Insert 2 rows at row 6 of sheet Ledger." & vbLf
        t = t & "1|n|A6|Put ""freight"" in cell Ledger!A6." & vbLf
        t = t & "1|n|B6|Put 1 in cell Ledger!B6." & vbLf
        t = t & "1|n|C6|Put 400 in cell Ledger!C6." & vbLf
        t = t & "1|n|D6|Put the formula ""=B6*C6"" in cell Ledger!D6." & vbLf
        t = t & "1|n|A7|Put ""insurance"" in cell Ledger!A7." & vbLf
        t = t & "1|n|B7|Put 1 in cell Ledger!B7." & vbLf
        t = t & "1|n|C7|Put 250 in cell Ledger!C7." & vbLf
        t = t & "1|n|D7|Put the formula ""=B7*C7"" in cell Ledger!D7." & vbLf
        t = t & "0|-||Errors that appeared (1)" & vbLf
        t = t & "0|n|B14|Cell Ledger!B14 now shows #REF!. Its formula lost what it referred to." & vbLf
        t = t & "0|-||What moved because of it (5)" & vbLf
        t = t & "0|-||" & movedNote & vbLf
        t = t & "1|n|D11|Cell Ledger!D11 went from 2000 to 2500." & vbLf
        t = t & "1|n|D13|Cell Ledger!D13 went from 0.25 to 0.2." & vbLf
        t = t & "1|n|B1|Cell 'Q4 Plan'!B1 went from 2000 to 2500." & vbLf
        t = t & "1|n|B3|Cell 'Q4 Plan'!B3 went from 12 to 13." & vbLf
        t = t & "1|n|B4|Cell 'Q4 Plan'!B4 went from 2100 to 2600." & vbLf
    Case 33
        t = t & "0|-||What was done (11)" & vbLf
        t = t & "0|n|C:C|Insert a column before column C of sheet Ledger." & vbLf
        t = t & "1|n|C1|Put ""Unit"" in cell Ledger!C1." & vbLf
        t = t & "1|n|C2|Put ""box"" in cell Ledger!C2." & vbLf
        t = t & "1|n|C3|Put ""bottle"" in cell Ledger!C3." & vbLf
        t = t & "1|n|C4|Put ""ream"" in cell Ledger!C4." & vbLf
        t = t & "1|n|C5|Put ""box"" in cell Ledger!C5." & vbLf
        t = t & "1|n|C6|Put ""box"" in cell Ledger!C6." & vbLf
        t = t & "1|n|C7|Put ""sheet"" in cell Ledger!C7." & vbLf
        t = t & "1|n|C8|Put ""roll"" in cell Ledger!C8." & vbLf
        t = t & "1|n|C9|Put ""sheet"" in cell Ledger!C9." & vbLf
        t = t & "0|n|B2|Put 35 in cell Ledger!B2." & vbLf
        t = t & "0|-||What moved because of it (6)" & vbLf
        t = t & "0|-||" & movedNote & vbLf
        t = t & "1|n|E2|Cell Ledger!E2 went from 200 to 700." & vbLf
        t = t & "1|n|E10|Cell Ledger!E10 went from 2000 to 2500." & vbLf
        t = t & "1|n|E12|Cell Ledger!E12 went from 0.25 to 0.2." & vbLf
        t = t & "1|n|B1|Cell 'Q4 Plan'!B1 went from 2000 to 2500." & vbLf
        t = t & "1|n|B2|Cell 'Q4 Plan'!B2 went from 500 to 700." & vbLf
        t = t & "1|n|B4|Cell 'Q4 Plan'!B4 went from 2100 to 2600." & vbLf
    Case 37
        t = t & "0|-||What was done (4)" & vbLf
        t = t & "0|n||Show sheet ""Rates""." & vbLf
        t = t & "0|n||Sheet ""Summary"" went from visible to very hidden." & vbLf
        t = t & "0|n|1:2|Insert 2 rows at row 1 of sheet ""Q4 Plan""." & vbLf
    Case 0
        t = t & "0|-||What was done (42)" & vbLf
        t = t & "0|o||Delete sheet ""Gone""." & vbLf
        t = t & "0|n||Add a sheet called ""Added"". It is very hidden." & vbLf
        t = t & "0|n||Hide sheet ""Notes""." & vbLf
        t = t & "0|n||Show sheet ""Stock""." & vbLf
        t = t & "0|-||The name Fresh is new. It refers to Ledger!$A$1." & vbLf
        t = t & "0|-||The name Long is new. It refers to a formula of 121 characters." & vbLf
        t = t & "0|-||The name Old is gone. It referred to 0.07." & vbLf
        t = t & "0|-||The name Rate now refers to Ledger!$B$3. It referred to Ledger!$B$2." & vbLf
        t = t & "0|-||The Table Sales now covers Ledger!A1:B6. It covered Ledger!A1:B5." & vbLf
        t = t & "0|n|B2|Put 35 in cell Ledger!B2." & vbLf
        t = t & "0|n|D2:D6|5 cells in a column were given values: Ledger!D2:D6." & vbLf
        t = t & "1|n|D2|Put 1 in cell Ledger!D2." & vbLf
        t = t & "1|n|D3|Put 2 in cell Ledger!D3." & vbLf
        t = t & "1|n|D4|Put 3 in cell Ledger!D4." & vbLf
        t = t & "1|n|D5|Put 4 in cell Ledger!D5." & vbLf
        t = t & "1|n|D6|Put 5 in cell Ledger!D6." & vbLf
        t = t & "0|n|E2:E5|4 cells in a column were given formulas like ""=D2*2"": Ledger!E2:E5." & vbLf
        t = t & "1|n|E2|Put the formula ""=D2*2"" in cell Ledger!E2." & vbLf
        t = t & "1|n|E3|Put the formula ""=D3*2"" in cell Ledger!E3." & vbLf
        t = t & "1|n|E4|Put the formula ""=D4*2"" in cell Ledger!E4." & vbLf
        t = t & "1|n|E5|Put the formula ""=D5*2"" in cell Ledger!E5." & vbLf
        t = t & "0|n|F2:F5|4 cells in a column were cleared: Ledger!F2:F5." & vbLf
        t = t & "1|n|F2|Clear cell Ledger!F2." & vbLf
        t = t & "1|n|F3|Clear cell Ledger!F3." & vbLf
        t = t & "1|n|F4|Clear cell Ledger!F4." & vbLf
        t = t & "1|n|F5|Clear cell Ledger!F5." & vbLf
        t = t & "0|n|G2|Put 1000000000000000 in cell Ledger!G2." & vbLf
        t = t & "0|n|H2|Put a text of 61 characters in cell Ledger!H2." & vbLf
        t = t & "0|n|I2|Cell Ledger!I2 now holds #REF!." & vbLf
        t = t & "0|n|J2|Put the date 2026-12-28 in cell Ledger!J2." & vbLf
        t = t & "0|n|K2|Put 1E+400 in cell Ledger!K2." & vbLf
        t = t & "0|n|L2|Put 1 in cell Ledger!L2." & vbLf
        t = t & "0|n|B3|Put ""say """"hi"""""" in cell Ledger!B3." & vbLf
        t = t & "0|n|G3|Put -0.000045 in cell Ledger!G3." & vbLf
        t = t & "0|n|H3|Put a text of 9 characters in cell Ledger!H3." & vbLf
        t = t & "0|n|I3|Put the formula ""=2/0"" in cell Ledger!I3." & vbLf
        t = t & "0|n|L3|Put 2 in cell Ledger!L3." & vbLf
        t = t & "0|n|B4|Clear cell Ledger!B4." & vbLf
        t = t & "0|n|G4|Put 1.5E+25 in cell Ledger!G4." & vbLf
        t = t & "0|n|H4|Put a formula of 122 characters in cell Ledger!H4." & vbLf
        t = t & "0|n|B5|Put the formula ""=B2*2"" in cell Ledger!B5." & vbLf
        t = t & "0|n|L5|Put 3 in cell Ledger!L5." & vbLf
        t = t & "0|n|B6|Put false in cell Ledger!B6." & vbLf
        t = t & "0|n|C6|Put 0.0406834825061025 in cell Ledger!C6." & vbLf
        t = t & "0|n|L6|Put 4 in cell Ledger!L6." & vbLf
        t = t & "0|-||Errors that appeared (5)" & vbLf
        t = t & "0|n|C3|Cell Ledger!C3 now shows #DIV/0!. Its formula did not change." & vbLf
        t = t & "0|n|C4|Cell Ledger!C4 now shows #REF!. Its formula is new." & vbLf
        t = t & "0|n|C5|Cell Ledger!C5 now shows #REF!. Its formula lost what it referred to." & vbLf
        t = t & "0|n|I5|Cell Ledger!I5 now shows #DIV/0!. Its formula changed." & vbLf
        t = t & "0|n|I6|Cell Ledger!I6 now shows #N/A." & vbLf
        t = t & "0|-||What moved because of it (5)" & vbLf
        t = t & "0|-||" & movedNote & vbLf
        t = t & "1|n|C2|Cell Ledger!C2 went from 11 to 36." & vbLf
        t = t & "1|n|I4|Cell Ledger!I4 went from #N/A to 5." & vbLf
        t = t & "1|n|C7|Cell Ledger!C7 went from true to false." & vbLf
        t = t & "1|n|D7|Cell Ledger!D7 went from ""old"" to ""say """"hi""""""." & vbLf
        t = t & "1|n|B1|Cell 'Q4 Plan'!B1 went from 11 to 36." & vbLf
    Case -1
        t = t & "0|-||What was done (42)" & vbLf
        t = t & "0|o||Delete sheet ""Gone""." & vbLf
        t = t & "0|n||Add a sheet called ""Added"". It is very hidden." & vbLf
        t = t & "0|-||This part stops here. 40 more changes are not listed." & vbLf
        t = t & "0|-||Errors that appeared (5)" & vbLf
        t = t & "0|n|C3|Cell Ledger!C3 now shows #DIV/0!. Its formula did not change." & vbLf
        t = t & "0|n|C4|Cell Ledger!C4 now shows #REF!. Its formula is new." & vbLf
        t = t & "0|-||This part stops here. 3 more changes are not listed." & vbLf
        t = t & "0|-||What moved because of it (5)" & vbLf
        t = t & "0|-||" & movedNote & vbLf
        t = t & "1|n|C2|Cell Ledger!C2 went from 11 to 36." & vbLf
        t = t & "1|n|I4|Cell Ledger!I4 went from #N/A to 5." & vbLf
        t = t & "0|-||This part stops here. 3 more changes are not listed." & vbLf
    Case -4
        t = t & "0|-||What was done (12)" & vbLf
        t = t & "0|n|B:C|Insert 2 columns before column B of sheet Wide." & vbLf
        t = t & "1|n|B1|Put ""p1"" in cell Wide!B1." & vbLf
        t = t & "1|n|C1|Put ""q1"" in cell Wide!C1." & vbLf
        t = t & "1|n|B2|Put ""p2"" in cell Wide!B2." & vbLf
        t = t & "1|n|C2|Put ""q2"" in cell Wide!C2." & vbLf
        t = t & "1|n|B3|Put ""p3"" in cell Wide!B3." & vbLf
        t = t & "1|n|C3|Put ""q3"" in cell Wide!C3." & vbLf
        t = t & "1|n|B4|Put ""p4"" in cell Wide!B4." & vbLf
        t = t & "1|n|C4|Put ""q4"" in cell Wide!C4." & vbLf
        t = t & "1|n|B5|Put ""p5"" in cell Wide!B5." & vbLf
        t = t & "1|n|C5|Put ""q5"" in cell Wide!C5." & vbLf
    Case -5
        t = t & "0|-||What was done (2)" & vbLf
        t = t & "0|o|B:C|Delete columns B through C of sheet Wide. Those are their letters in the older version." & vbLf
    Case -3
        t = "1 sheet added, 1 sheet deleted, 2 sheets hidden or shown, 4 names changed, 1 Table changed, and 43 cells changed. 66 cells were compared." & vbLf
    End Select
    If Len(t) > 0 Then t = Left$(t, Len(t) - 1)
    ListWanted = t
End Function

' What no case of the file has, on two workbooks handed over by hand:
' every kind of sentence; an error that appeared, told apart from what
' was done; a column of like edits said once; the third part's lines
' read in the words a cell shows a number in; a part that stops at its
' most; what changed counted in one line; and a numeral read as the
' number it spells. How many of them failed, each said in findings.
Public Function DiffTestList(ByRef findings As String) As Long
    VLA_Provenance.VlaClosedToCells "DiffTestList"
    Dim failures As Long, lineCount As Long, puts As Long, went As Long
    Dim what As Long, part As Long, level As Long
    Dim why As String, words As String, factCell As String
    Dim held As Double
    Dim fits As Boolean

    ListGiven
    VLA_Diff.DiffRun False
    why = ListFault()
    If Len(why) = 0 Then why = ListDiffers(ListWanted(0), 1000000)
    ListSaid failures, findings, "the kinds of sentence", why
    ListSaid failures, findings, "two lines kept a part", ListDiffers(ListWanted(-1), 2)

    ' What changed, counted, and a fact said in the words its cell shows:
    ' an instruction keeps the numeral Frazaro reads.
    VLA_DiffList.DiffListBuild 1000000, lineCount
    VLA_DiffList.DiffListSummary words
    If words <> ListWanted(-3) Then
        ListSaid failures, findings, "the count's line", "it is " & Shown(words)
    End If
    ' What a line keeps beside its words, which the writer puts in the
    ' list's other columns and makes its link of.
    ListKeeps failures, findings, lineCount, "Put 35 in cell Ledger!B2.", "Ledger|B2|2|2|1|10||1|35|"
    ListKeeps failures, findings, lineCount, "Cell Ledger!C2 went from 11 to 36.", _
              "Ledger|C2|2|3|1|11|=B2+1|1|36|=B2+1"
    ListKeeps failures, findings, lineCount, "Cell 'Q4 Plan'!B1 went from 11 to 36.", _
              "Q4 Plan|B1|1|2|1|11|=Ledger!C2|1|36|=Ledger!C2"
    ListKeeps failures, findings, lineCount, "Cell Ledger!C5 now shows #REF!. Its formula lost what it referred to.", _
              "Ledger|C5|5|3|1|3|=B9|4|#REF!|=#REF!"
    ListKeeps failures, findings, lineCount, "Delete sheet ""Gone"".", "Gone|A1|0|0|2|visible||0||"
    ListKeeps failures, findings, lineCount, "Hide sheet ""Notes"".", "Notes|A1|0|0|2|visible||2|hidden|"
    ListKeeps failures, findings, lineCount, "The name Rate now refers to Ledger!$B$3. It referred to Ledger!$B$2.", _
              "||0|0|2|Ledger!$B$2||2|Ledger!$B$3|"
    ListKeeps failures, findings, lineCount, "5 cells in a column were given values: Ledger!D2:D6.", _
              "Ledger|D2:D6|0|0|0|||0||"
    puts = ListLineOf(lineCount, "Put 35 in cell Ledger!B2.")
    went = ListLineOf(lineCount, "Cell Ledger!C2 went from 11 to 36.")
    If puts = 0 Or went = 0 Then
        ListSaid failures, findings, "the words a cell shows", "the two lines they are tried on are not in the list"
    Else
        VLA_DiffList.DiffListFact puts, factCell
        If Len(factCell) > 0 Then
            ListSaid failures, findings, "the words a cell shows", "an instruction is taken for a fact about " & Shown(factCell)
        End If
        VLA_DiffList.DiffListFact went, factCell
        If factCell <> "Ledger!C2" Then
            ListSaid failures, findings, "the words a cell shows", "a fact's cell is " & Shown(factCell)
        End If
    End If
    VLA_DiffList.DiffListEmpty
    VLA_DiffList.DiffListLine 1, what, part, level, words
    If what <> 0 Or Len(words) > 0 Then
        ListSaid failures, findings, "a list let go", "it still has a line: " & Shown(words)
    End If
    VLA_DiffList.DiffListFact 1, factCell
    If Len(factCell) > 0 Then
        ListSaid failures, findings, "a list let go", "it still has a fact about " & Shown(factCell)
    End If
    ' A fact's words are asked after the list is let go, since they keep
    ' nothing: a number in the words its cell shows, any other value in
    ' its own, and a number handed no words as its numeral.
    VLA_DiffList.DiffListWent "Ledger!C2", VLA_Diff.DIFF_NUMBER, "11", "$11.00", VLA_Diff.DIFF_NUMBER, "36", "$36.00", words
    If words <> "Cell Ledger!C2 went from $11.00 to $36.00." Then
        ListSaid failures, findings, "the words a cell shows", "a fact is " & Shown(words)
    End If
    VLA_DiffList.DiffListWent "Ledger!C2", VLA_Diff.DIFF_TEXT, "low", "$1.00", VLA_Diff.DIFF_NUMBER, "0.5", "", words
    If words <> "Cell Ledger!C2 went from ""low"" to 0.5." Then
        ListSaid failures, findings, "the words a cell shows", "a fact of a text and a bare number is " & Shown(words)
    End If
    VLA_DiffList.DiffListWent "Ledger!C2", VLA_Diff.DIFF_NUMBER, "1", "Jan 1", VLA_Diff.DIFF_NONE, "", "Jan 2", words
    If words <> "Cell Ledger!C2 went from Jan 1 to nothing." Then
        ListSaid failures, findings, "the words a cell shows", "a fact of a number and nothing is " & Shown(words)
    End If

    ' Columns one beside the other, put in and taken out, each said once.
    ListGivenWide True
    VLA_Diff.DiffRun False
    why = ListFault()
    If Len(why) = 0 Then why = ListDiffers(ListWanted(-4), 1000000)
    ListSaid failures, findings, "two columns put in", why
    ListGivenWide False
    VLA_Diff.DiffRun False
    why = ListFault()
    If Len(why) = 0 Then why = ListDiffers(ListWanted(-5), 1000000)
    ListSaid failures, findings, "two columns taken out", why
    VLA_Diff.DiffBegin

    ' A numeral as its number, and the ones that spell none a cell holds.
    VLA_DiffList.DiffListNumber "35", held, fits
    If Not fits Or held <> 35# Then ListSaid failures, findings, "a numeral read", "35 was not read as 35"
    VLA_DiffList.DiffListNumber "-0.5", held, fits
    If Not fits Or held <> -0.5 Then ListSaid failures, findings, "a numeral read", "-0.5 was not read as -0.5"
    VLA_DiffList.DiffListNumber "1E+15", held, fits
    If Not fits Or held <> 1E+15 Then ListSaid failures, findings, "a numeral read", "1E+15 was not read as 1E+15"
    VLA_DiffList.DiffListNumber "1.79769313486232E+308", held, fits
    If fits Then ListSaid failures, findings, "a numeral read", "a numeral past every number a cell holds was read"
    VLA_DiffList.DiffListNumber "1E+400", held, fits
    If fits Then ListSaid failures, findings, "a numeral read", "1E+400 was read"
    VLA_DiffList.DiffListNumber "12a", held, fits
    If fits Then ListSaid failures, findings, "a numeral read", "12a was read"
    VLA_DiffList.DiffListNumber "", held, fits
    If fits Then ListSaid failures, findings, "a numeral read", "an empty numeral was read"
    DiffTestList = failures
End Function

' One thing wrong with the list, said in the report; nothing where why is
' empty.
Private Sub ListSaid(ByRef failures As Long, ByRef findings As String, ByVal what As String, ByVal why As String)
    If Len(why) = 0 Then Exit Sub
    failures = failures + 1
    findings = findings & "FAIL the list, " & what & ": " & why & vbCrLf
End Sub

' DiffTestList's two workbooks, handed to the comparison. The older has
' five sheets and the newer five, one of each in the other no longer or
' not yet; Ledger is where the cells differ, each column of it one kind
' of change, between a row of headings and a last row that stand; its
' last column has four like edits that do not stand one under the other.
Private Sub ListGiven()
    Dim side As Long, k As Long
    VLA_Diff.DiffBegin
    For side = 0 To 1
        VLA_Diff.DiffSheet side, "Ledger", "visible"
        For k = 1 To 12
            ListText 1, k, "heading " & CStr(k)
        Next k
        If side = 0 Then
            ListText 2, 1, "a"
            ListNumber 2, 2, "10", 10#, ""
            ListNumber 2, 3, "11", 11#, "=B2+1"
            ListNumber 2, 6, "1", 1#, ""
            ListNumber 2, 7, "1", 1#, ""
            ListText 2, 8, "x"
            VLA_Diff.DiffCell 2, 9, VLA_Diff.DIFF_ERROR, "#N/A", 0#, ""
            ListNumber 2, 10, "1", 1#, ""
            ListNumber 2, 11, "1", 1#, ""
            ListText 3, 1, "b"
            ListText 3, 2, "old"
            ListNumber 3, 3, "0.2", 0.2, "=1/B4"
            ListNumber 3, 6, "2", 2#, ""
            ListNumber 3, 7, "1", 1#, ""
            ListText 3, 8, "x"
            VLA_Diff.DiffCell 3, 9, VLA_Diff.DIFF_ERROR, "#DIV/0!", 0#, "=1/0"
            ListText 4, 1, "c"
            ListNumber 4, 2, "5", 5#, ""
            ListNumber 4, 3, "7", 7#, ""
            ListNumber 4, 6, "3", 3#, ""
            ListNumber 4, 7, "1", 1#, ""
            ListText 4, 8, "x"
            VLA_Diff.DiffCell 4, 9, VLA_Diff.DIFF_ERROR, "#N/A", 0#, "=B2"
            ListText 5, 1, "d"
            ListNumber 5, 3, "3", 3#, "=B9"
            ListNumber 5, 6, "4", 4#, ""
            ListNumber 5, 9, "10", 10#, "=B2"
            ListText 6, 1, "e"
            VLA_Diff.DiffCell 6, 2, VLA_Diff.DIFF_BOOL, "true", 0#, ""
            ListNumber 6, 3, "1", 1#, ""
            ListNumber 6, 9, "1", 1#, ""
            ListText 7, 1, "f"
            VLA_Diff.DiffCell 7, 3, VLA_Diff.DIFF_BOOL, "true", 0#, "=B6"
            VLA_Diff.DiffCell 7, 4, VLA_Diff.DIFF_TEXT, "old", 0#, "=B3"
        Else
            ListText 2, 1, "a"
            ListNumber 2, 2, "35", 35#, ""
            ListNumber 2, 3, "36", 36#, "=B2+1"
            ListNumber 2, 4, "1", 1#, ""
            ListNumber 2, 5, "2", 2#, "=D2*2"
            ListNumber 2, 7, "1E+15", 1E+15, ""
            ListText 2, 8, String$(61, "z")
            VLA_Diff.DiffCell 2, 9, VLA_Diff.DIFF_ERROR, "#REF!", 0#, ""
            VLA_Diff.DiffCell 2, 10, VLA_Diff.DIFF_DATE, "2026-12-28", 0#, ""
            VLA_Diff.DiffCell 2, 11, VLA_Diff.DIFF_UNREAD, "1E+400", 0#, ""
            ListNumber 2, 12, "1", 1#, ""
            ListText 3, 1, "b"
            ListText 3, 2, "say ""hi"""
            VLA_Diff.DiffCell 3, 3, VLA_Diff.DIFF_ERROR, "#DIV/0!", 0#, "=1/B4"
            ListNumber 3, 4, "2", 2#, ""
            ListNumber 3, 5, "4", 4#, "=D3*2"
            ListNumber 3, 7, "-4.5E-05", -0.000045, ""
            ListText 3, 8, "two" & vbLf & "lines"
            VLA_Diff.DiffCell 3, 9, VLA_Diff.DIFF_ERROR, "#DIV/0!", 0#, "=2/0"
            ListNumber 3, 12, "2", 2#, ""
            ListText 4, 1, "c"
            VLA_Diff.DiffCell 4, 3, VLA_Diff.DIFF_ERROR, "#REF!", 0#, "=#REF!+1"
            ListNumber 4, 4, "3", 3#, ""
            ListNumber 4, 5, "6", 6#, "=D4*2"
            ListNumber 4, 7, "1.5E+25", 1.5E+25, ""
            ListNumber 4, 8, "1", 1#, "=" & String$(121, "1")
            ListNumber 4, 9, "5", 5#, "=B2"
            ListText 5, 1, "d"
            ListNumber 5, 2, "70", 70#, "=B2*2"
            VLA_Diff.DiffCell 5, 3, VLA_Diff.DIFF_ERROR, "#REF!", 0#, "=#REF!"
            ListNumber 5, 4, "4", 4#, ""
            ListNumber 5, 5, "8", 8#, "=D5*2"
            VLA_Diff.DiffCell 5, 9, VLA_Diff.DIFF_ERROR, "#DIV/0!", 0#, "=B2/0"
            ListNumber 5, 12, "3", 3#, ""
            ListText 6, 1, "e"
            VLA_Diff.DiffCell 6, 2, VLA_Diff.DIFF_BOOL, "false", 0#, ""
            ListNumber 6, 3, "4.06834825061025E-02", 0.0406834825061025, ""
            ListNumber 6, 4, "5", 5#, ""
            VLA_Diff.DiffCell 6, 9, VLA_Diff.DIFF_ERROR, "#N/A", 0#, ""
            ListNumber 6, 12, "4", 4#, ""
            ListText 7, 1, "f"
            VLA_Diff.DiffCell 7, 3, VLA_Diff.DIFF_BOOL, "false", 0#, "=B6"
            VLA_Diff.DiffCell 7, 4, VLA_Diff.DIFF_TEXT, "say ""hi""", 0#, "=B3"
        End If
        ListText 8, 1, "end"
        ListText 8, 2, "x"
        If side = 0 Then
            VLA_Diff.DiffSheet side, "Gone", "visible"
            ListText 1, 1, "g"
            VLA_Diff.DiffSheet side, "Notes", "visible"
            ListText 1, 1, "n"
            VLA_Diff.DiffSheet side, "Stock", "hidden"
            ListText 1, 1, "s"
        Else
            VLA_Diff.DiffSheet side, "Notes", "hidden"
            ListText 1, 1, "n"
            VLA_Diff.DiffSheet side, "Stock", "visible"
            ListText 1, 1, "s"
        End If
        VLA_Diff.DiffSheet side, "Q4 Plan", "visible"
        ListText 1, 1, "Total"
        If side = 0 Then
            ListNumber 1, 2, "11", 11#, "=Ledger!C2"
        Else
            ListNumber 1, 2, "36", 36#, "=Ledger!C2"
            VLA_Diff.DiffSheet side, "Added", "very-hidden"
            ListText 1, 1, "a"
        End If
    Next side
    VLA_Diff.DiffName 0, "Rate", "Ledger!$B$2"
    VLA_Diff.DiffName 0, "Old", "0.07"
    VLA_Diff.DiffName 1, "Rate", "Ledger!$B$3"
    VLA_Diff.DiffName 1, "Fresh", "Ledger!$A$1"
    VLA_Diff.DiffName 1, "Long", String$(121, "9")
    VLA_Diff.DiffTable 0, "Sales", VLA_Diff.DiffPlace("Ledger", "A1:B5")
    VLA_Diff.DiffTable 1, "Sales", VLA_Diff.DiffPlace("Ledger", "A1:B6")
End Sub

' A sheet of two columns and the same sheet with two more between them:
' the older and the newer where putIn, and the other way round where not.
Private Sub ListGivenWide(ByVal putIn As Boolean)
    Dim side As Long, r As Long
    Dim wide As Boolean
    VLA_Diff.DiffBegin
    For side = 0 To 1
        wide = (side = 1)
        If Not putIn Then wide = Not wide
        VLA_Diff.DiffSheet side, "Wide", "visible"
        For r = 1 To 5
            ListText r, 1, "r" & CStr(r)
            If wide Then
                ListText r, 2, "p" & CStr(r)
                ListText r, 3, "q" & CStr(r)
                ListNumber r, 4, CStr(r), CDbl(r), ""
            Else
                ListNumber r, 2, CStr(r), CDbl(r), ""
            End If
        Next r
    Next side
End Sub

' The line of the list that says these words, 0 where none does.
Private Function ListLineOf(ByVal lineCount As Long, ByVal wantedWords As String) As Long
    Dim i As Long, what As Long, part As Long, level As Long
    Dim words As String
    For i = 1 To lineCount
        VLA_DiffList.DiffListLine i, what, part, level, words
        If words = wantedWords Then
            ListLineOf = i
            Exit Function
        End If
    Next i
End Function

' What the line that says these words keeps beside them, held to what is
' wanted: its sheet, where its link goes, its row and its column, then
' each side's kind, text and formula, parted by bars.
Private Sub ListKeeps(ByRef failures As Long, ByRef findings As String, ByVal lineCount As Long, _
                      ByVal wantedWords As String, ByVal wanted As String)
    Dim i As Long, side As Long, rowAt As Long, colAt As Long, oldKind As Long, newKind As Long
    Dim sheetName As String, place As String, linkTo As String, got As String
    Dim oldText As String, oldFormula As String, newText As String, newFormula As String
    i = ListLineOf(lineCount, wantedWords)
    If i = 0 Then
        ListSaid failures, findings, "what a line keeps", "no line says " & Shown(wantedWords)
        Exit Sub
    End If
    VLA_DiffList.DiffListPlace i, sheetName, place, side, linkTo, rowAt, colAt
    VLA_DiffList.DiffListSides i, oldKind, oldText, oldFormula, newKind, newText, newFormula
    got = sheetName & "|" & linkTo & "|" & CStr(rowAt) & "|" & CStr(colAt) & "|" & CStr(oldKind) & "|" & _
          oldText & "|" & oldFormula & "|" & CStr(newKind) & "|" & newText & "|" & newFormula
    If got <> wanted Then
        ListSaid failures, findings, "what a line keeps", Shown(wantedWords) & " keeps " & Shown(got) & _
                 ", wanted " & Shown(wanted)
    End If
End Sub

Private Sub ListText(ByVal rowNum As Long, ByVal colNum As Long, ByVal s As String)
    VLA_Diff.DiffCell rowNum, colNum, VLA_Diff.DIFF_TEXT, s, 0#, ""
End Sub

Private Sub ListNumber(ByVal rowNum As Long, ByVal colNum As Long, ByVal numeral As String, _
                       ByVal held As Double, ByVal formulaText As String)
    VLA_Diff.DiffCell rowNum, colNum, VLA_Diff.DIFF_NUMBER, numeral, held, formulaText
End Sub
