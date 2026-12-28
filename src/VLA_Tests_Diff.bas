Attribute VB_Name = "VLA_Tests_Diff"
Option Explicit
Public Const VLA_TESTS_DIFF_VERSION As String = "SEC.35"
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
    If Len(findings) > 0 Then Debug.Print findings
    If cases = 0 Then
        verdict = "FAIL: no case was read from " & casesPath
    ElseIf failures = 0 Then
        verdict = "PASS: " & CStr(cases) & " cases, each compared twice, the numbers' vectors, and what a comparison leaves"
    Else
        verdict = "FAIL: " & CStr(failures) & " failed of " & CStr(cases) & " cases, the numbers' vectors and what a comparison leaves"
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
