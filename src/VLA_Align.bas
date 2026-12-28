Attribute VB_Name = "VLA_Align"
Option Explicit
Option Private Module
Public Const VLA_ALIGN_VERSION As String = "SEC.35"
' SEC.35: a formula in a cell of any open workbook can call a public
' Function of this module by its name. These are not for cells, and each
' asks VLA_Provenance.VlaClosedToCells first: AlignNumberHex and
' AlignStill. The module says Option Private Module, which keeps its
' functions out of Excel's lists and closes nothing by itself.
' AlignOldOf is the module's own now. AlignIdOfText, AlignIdOfNumber,
' AlignIsStill and AlignNewOf stay open, called once a cell or a line by a
' comparison: VLA_Diff.DiffRun empties their tables as it ends, so they
' answer nothing about a workbook compared.
' AXM.11: WHERE EACH ROW AND COLUMN OF A SHEET WENT, between two versions
' of it. This is core/src/reflect/align.rs (PORT.19) written again in VBA,
' for the add-in's "what changed" (VLA_Diff.bas): Excel on a managed
' machine may not start a program, so the add-in cannot ask the door, and
' compares two workbooks itself. Pure: no Excel object, no file, nothing
' raised. The Rust is the origin here and this the port, held to it case
' by case (scripts/reflect/diff_cases.txt, the core's writing, replayed by
' VLA_Tests_Diff.bas), so a rule changed in one is changed in the other.
'
' WHAT IT ANSWERS. Nothing in a workbook says that a row was put in. It is
' read back from what the two versions hold, in three steps. AlignSheet
' finds the columns and then the rows that stand in both, each cell reduced
' to a number standing for what it holds. An axis is the answer as runs:
' old places From..To now begin at New; an old place in no run was taken
' out, a new one no run reaches was put in. AlignMovedFormula rewrites an
' old formula's text as Excel rewrites it when the same rows and columns
' are put in and taken out, so that a formula which only moved compares
' equal. Whether an answer is used at all is VLA_Diff's to decide, by
' counting what each would have to say.
'
' THE NUMBER STANDING FOR WHAT A CELL HOLDS is written out in both
' languages and not left to a hash either has: two lanes of 32 bits, each
' taking a 16-bit unit and multiplying, and two closing rounds. A column
' is matched by the 64 smallest numbers of what it holds, so the order of
' the numbers decides an answer, and both writings must give the same
' ones. A lane is kept here as two halves of 16 bits, and each half of a
' multiplier is below 2^15, so no product passes a Long. The units are a
' word for the kind and then the text in UTF-16, a number its 64 bits from
' the highest 16 down, read off the Double by arithmetic alone.
'
' An axis is a handle, a Long, into this module's own store, since a pure
' module has no record to hand back; AlignBegin empties the store, and
' VLA_Diff calls it once a comparison.

Public Const ALIGN_MAX_ROW As Long = 1048576
Public Const ALIGN_MAX_COLUMN As Long = 16384

' The two lanes' multipliers, each as its halves.
Private Const LANE_A_HIGH As Long = 5718         ' 0x1656
Private Const LANE_A_LOW As Long = 26545         ' 0x67B1
Private Const LANE_B_HIGH As Long = 7047         ' 0x1B87
Private Const LANE_B_LOW As Long = 13715         ' 0x3593

' How many of a column's contents stand for it.
Private Const KEPT_NUMBERS As Long = 64
' A gap longer than this is paired from its top: it is empty rows.
Private Const LONG_GAP As Long = 4096
' The work a pair of stretches may cost when each of their lines is
' compared with each: beyond it the stretch is left unpaired.
Private Const PAIR_WORK As Double = 8000000#

' What a cell holds, by id: the two lanes of its number.
Private mIdOfText As Object
Private mIdOfNumber As Object
Private mIds As Long
Private mNumA() As Double
Private mNumB() As Double

' 2 ^ (i - 1074) for i = 0 To 2097, each exact.
Private mPow2() As Double
Private mPowReady As Boolean

' The axes: each a run of the runs' store.
Private mRunFrom() As Long
Private mRunTo() As Long
Private mRunNew() As Long
Private mRuns As Long
Private mAxFirst() As Long
Private mAxLen() As Long
Private mAxMax() As Long
Private mAxes As Long

' The lines being paired: the old version's are 1 To mLa, the new one's
' mLa + 1 To mLa + mLb. A line is one row or one column that holds
' something: where it stands, a number for the whole of it, and its cells
' in the cells' store, each a place across and what it holds.
Private mLa As Long
Private mLb As Long
Private mLineAt() As Long
Private mLineWhole() As Long
Private mLineFirst() As Long
Private mLineLen() As Long
Private mLines As Long
Private mCellPlace() As Long
Private mCellId() As Long
Private mCells As Long
Private mWholeOf As Object
Private mWholes As Long
' The new line each old line is paired with, or 0.
Private mPairOf() As Long

' What OnceInEach keeps by a line's whole number, and what it answers.
Private mSeenStamp() As Long
Private mSeenCountA() As Long
Private mSeenCountB() As Long
Private mSeenAtB() As Long
Private mStamp As Long
Private mAnchorA() As Long
Private mAnchorB() As Long

' ---------------------------------------------------------------------
'  The number standing for what a cell holds
' ---------------------------------------------------------------------

' Empties the store: the contents, and every axis.
Public Sub AlignBegin()
    Set mIdOfText = CreateObject("Scripting.Dictionary")
    mIdOfText.CompareMode = vbBinaryCompare
    Set mIdOfNumber = CreateObject("Scripting.Dictionary")
    mIdOfNumber.CompareMode = vbBinaryCompare
    mIds = 0
    ReDim mNumA(1 To 256)
    ReDim mNumB(1 To 256)
    mRuns = 0
    ReDim mRunFrom(1 To 64)
    ReDim mRunTo(1 To 64)
    ReDim mRunNew(1 To 64)
    mAxes = 0
    ReDim mAxFirst(1 To 16)
    ReDim mAxLen(1 To 16)
    ReDim mAxMax(1 To 16)
End Sub

' The id of a text of one kind: the kind's word is the number's first unit.
' Two contents have one id exactly when they have one number.
Public Function AlignIdOfText(ByVal kindWord As Long, ByVal contentText As String) As Long
    Dim key As String
    Dim aHigh As Long, aLow As Long, bHigh As Long, bLow As Long
    Dim i As Long, n As Long, unit As Long, id As Long
    key = ChrW$(48 + kindWord) & contentText
    If mIdOfText.Exists(key) Then
        AlignIdOfText = mIdOfText(key)
        Exit Function
    End If
    LanesStart aHigh, aLow, bHigh, bLow
    LanesUnit aHigh, aLow, bHigh, bLow, kindWord
    n = Len(contentText)
    For i = 1 To n
        unit = AscW(Mid$(contentText, i, 1))
        If unit < 0 Then unit = unit + 65536
        LanesUnit aHigh, aLow, bHigh, bLow, unit
    Next i
    id = IdOfLanes(aHigh, aLow, bHigh, bLow)
    mIdOfText(key) = id
    AlignIdOfText = id
End Function

' The id of a number: its kind's word, 1, and its 64 bits as four units.
' 0 and -0 are one number, as they compare.
Public Function AlignIdOfNumber(ByVal x As Double) As Long
    Dim aHigh As Long, aLow As Long, bHigh As Long, bLow As Long
    Dim u0 As Long, u1 As Long, u2 As Long, u3 As Long
    DoubleUnits x, u0, u1, u2, u3
    LanesStart aHigh, aLow, bHigh, bLow
    LanesUnit aHigh, aLow, bHigh, bLow, 1
    LanesUnit aHigh, aLow, bHigh, bLow, u0
    LanesUnit aHigh, aLow, bHigh, bLow, u1
    LanesUnit aHigh, aLow, bHigh, bLow, u2
    LanesUnit aHigh, aLow, bHigh, bLow, u3
    AlignIdOfNumber = IdOfLanes(aHigh, aLow, bHigh, bLow)
End Function

' An id's number as sixteen hexadecimal digits, for the tests' vectors.
Public Function AlignNumberHex(ByVal id As Long) As String
    VLA_Provenance.VlaClosedToCells "AlignNumberHex"
    Dim high As Long, low As Long
    high = Int(mNumA(id) / 65536#)
    low = mNumA(id) - CDbl(high) * 65536#
    AlignNumberHex = Hex4(high) & Hex4(low)
    high = Int(mNumB(id) / 65536#)
    low = mNumB(id) - CDbl(high) * 65536#
    AlignNumberHex = AlignNumberHex & Hex4(high) & Hex4(low)
End Function

Private Function Hex4(ByVal n As Long) As String
    Hex4 = Right$("000" & Hex$(n), 4)
End Function

Private Sub LanesStart(ByRef aHigh As Long, ByRef aLow As Long, ByRef bHigh As Long, ByRef bLow As Long)
    aHigh = 33052                                ' 0x811C9DC5
    aLow = 40389
    bHigh = 40503                                ' 0x9E3779B9
    bLow = 31161
End Sub

' One unit into both lanes: lane = (lane Xor unit) * multiplier, in 32 bits.
Private Sub LanesUnit(ByRef aHigh As Long, ByRef aLow As Long, ByRef bHigh As Long, ByRef bLow As Long, _
                      ByVal unit As Long)
    Dim t As Long
    aLow = aLow Xor unit
    t = aLow * LANE_A_LOW
    aHigh = (((aHigh * LANE_A_LOW) And 65535) + ((aLow * LANE_A_HIGH) And 65535) + (t \ 65536)) And 65535
    aLow = t And 65535
    bLow = bLow Xor unit
    t = bLow * LANE_B_LOW
    bHigh = (((bHigh * LANE_B_LOW) And 65535) + ((bLow * LANE_B_HIGH) And 65535) + (t \ 65536)) And 65535
    bLow = t And 65535
End Sub

' The closing rounds, then the id of the number the lanes make.
Private Function IdOfLanes(ByVal aHigh As Long, ByVal aLow As Long, ByVal bHigh As Long, ByVal bLow As Long) As Long
    Dim t As Long, pass As Long, id As Long
    Dim a As Double, b As Double
    Dim key As String
    For pass = 1 To 2
        aLow = aLow Xor aHigh
        t = aLow * LANE_A_LOW
        aHigh = (((aHigh * LANE_A_LOW) And 65535) + ((aLow * LANE_A_HIGH) And 65535) + (t \ 65536)) And 65535
        aLow = t And 65535
        bLow = bLow Xor bHigh
        t = bLow * LANE_B_LOW
        bHigh = (((bHigh * LANE_B_LOW) And 65535) + ((bLow * LANE_B_HIGH) And 65535) + (t \ 65536)) And 65535
        bLow = t And 65535
    Next pass
    a = CDbl(aHigh) * 65536# + CDbl(aLow)
    b = CDbl(bHigh) * 65536# + CDbl(bLow)
    key = CStr(a) & "/" & CStr(b)
    If mIdOfNumber.Exists(key) Then
        IdOfLanes = mIdOfNumber(key)
        Exit Function
    End If
    mIds = mIds + 1
    id = mIds
    If id > UBound(mNumA) Then
        ReDim Preserve mNumA(1 To id * 2)
        ReDim Preserve mNumB(1 To id * 2)
    End If
    mNumA(id) = a
    mNumB(id) = b
    mIdOfNumber(key) = id
    IdOfLanes = id
End Function

' Whether one id's number is below another's.
Private Function NumberBelow(ByVal id1 As Long, ByVal id2 As Long) As Boolean
    If mNumA(id1) < mNumA(id2) Then
        NumberBelow = True
    ElseIf mNumA(id1) = mNumA(id2) Then
        NumberBelow = (mNumB(id1) < mNumB(id2))
    End If
End Function

' A Double's 64 bits as four units of 16, the highest first, by arithmetic
' alone: every step is a multiplication or a division by a power of two,
' or the whole part of one, and so exact.
Private Sub DoubleUnits(ByVal x As Double, ByRef u0 As Long, ByRef u1 As Long, ByRef u2 As Long, ByRef u3 As Long)
    Dim ax As Double, fraction As Double, low As Double
    Dim e As Long, signBit As Long, biased As Long, top As Long
    u0 = 0
    u1 = 0
    u2 = 0
    u3 = 0
    If x = 0# Then Exit Sub
    If Not mPowReady Then MakePowers
    If x < 0# Then
        signBit = 32768
        ax = -x
    Else
        ax = x
    End If
    If ax < mPow2(52) Then
        ' Below 2^-1022: no leading 1, and the fraction counts 2^-1074s.
        biased = 0
        fraction = (ax * mPow2(1611)) * mPow2(1611)
    Else
        e = Int(Log(ax) / Log(2#))
        If e > 1023 Then e = 1023
        If e < -1022 Then e = -1022
        Do While ax < mPow2(e + 1074)
            e = e - 1
        Loop
        Do While e < 1023
            If ax < mPow2(e + 1075) Then Exit Do
            e = e + 1
        Loop
        biased = e + 1023
        ' mPow2(1126) is 2 ^ 52, written so since a numeral of sixteen
        ' digits is not kept as it is typed.
        fraction = (ax / mPow2(e + 1074) - 1#) * mPow2(1126)
    End If
    top = Int(fraction / 4294967296#)
    low = fraction - CDbl(top) * 4294967296#
    u0 = signBit + biased * 16 + (top \ 65536)
    u1 = top And 65535
    u2 = Int(low / 65536#)
    u3 = low - CDbl(u2) * 65536#
End Sub

Private Sub MakePowers()
    Dim i As Long
    Dim p As Double
    ReDim mPow2(0 To 2097)
    p = 1#
    For i = 1074 To 2097
        mPow2(i) = p
        If i < 2097 Then p = p * 2#
    Next i
    p = 1#
    For i = 1073 To 0 Step -1
        p = p / 2#
        mPow2(i) = p
    Next i
    mPowReady = True
End Sub

' ---------------------------------------------------------------------
'  An axis: where rows went, or columns
' ---------------------------------------------------------------------

Private Function NewAxis(ByVal maxPlace As Long) As Long
    mAxes = mAxes + 1
    If mAxes > UBound(mAxFirst) Then
        ReDim Preserve mAxFirst(1 To mAxes * 2)
        ReDim Preserve mAxLen(1 To mAxes * 2)
        ReDim Preserve mAxMax(1 To mAxes * 2)
    End If
    mAxFirst(mAxes) = mRuns + 1
    mAxLen(mAxes) = 0
    mAxMax(mAxes) = maxPlace
    NewAxis = mAxes
End Function

' One more run of the axis being made, which is always the last made.
Private Sub PushRun(ByVal fromPlace As Long, ByVal toPlace As Long, ByVal newPlace As Long)
    mRuns = mRuns + 1
    If mRuns > UBound(mRunFrom) Then
        ReDim Preserve mRunFrom(1 To mRuns * 2)
        ReDim Preserve mRunTo(1 To mRuns * 2)
        ReDim Preserve mRunNew(1 To mRuns * 2)
    End If
    mRunFrom(mRuns) = fromPlace
    mRunTo(mRuns) = toPlace
    mRunNew(mRuns) = newPlace
    mAxLen(mAxes) = mAxLen(mAxes) + 1
End Sub

' An axis on which nothing moved.
Public Function AlignStill(ByVal maxPlace As Long) As Long
    VLA_Provenance.VlaClosedToCells "AlignStill"
    AlignStill = NewAxis(maxPlace)
    PushRun 1, maxPlace, 1
End Function

Public Function AlignIsStill(ByVal axis As Long) As Boolean
    If mAxLen(axis) = 1 Then
        If mRunFrom(mAxFirst(axis)) = 1 Then AlignIsStill = (mRunNew(mAxFirst(axis)) = 1)
    End If
End Function

' Where an old place stands now; 0 where it was taken out, or pushed off
' the sheet.
Public Function AlignNewOf(ByVal axis As Long, ByVal oldPlace As Long) As Long
    Dim low As Long, high As Long, middle As Long, n As Long
    low = mAxFirst(axis)
    high = low + mAxLen(axis)
    Do While low < high
        middle = (low + high) \ 2
        If mRunTo(middle) < oldPlace Then low = middle + 1 Else high = middle
    Loop
    If low >= mAxFirst(axis) + mAxLen(axis) Then Exit Function
    If mRunFrom(low) > oldPlace Then Exit Function
    n = mRunNew(low) + (oldPlace - mRunFrom(low))
    If n <= mAxMax(axis) Then AlignNewOf = n
End Function

' Where a new place stood; 0 where it was put in. The module's own since
' SEC.35: nothing outside calls it, and a public Function is one more a
' formula in a cell can name.
Private Function AlignOldOf(ByVal axis As Long, ByVal newPlace As Long) As Long
    Dim low As Long, high As Long, middle As Long, o As Long
    low = mAxFirst(axis)
    high = low + mAxLen(axis)
    Do While low < high
        middle = (low + high) \ 2
        If mRunNew(middle) <= newPlace Then low = middle + 1 Else high = middle
    Loop
    If low = mAxFirst(axis) Then Exit Function
    low = low - 1
    o = mRunFrom(low) + (newPlace - mRunNew(low))
    If o <= mRunTo(low) Then AlignOldOf = o
End Function

' The old places taken out, in order: how many, and with wanted the places
' themselves in places(1 To the count).
Public Function AlignRemoved(ByVal axis As Long, ByVal wanted As Boolean, ByRef places() As Long) As Long
    Dim r As Long, nextPlace As Long, p As Long, n As Long
    nextPlace = 1
    For r = mAxFirst(axis) To mAxFirst(axis) + mAxLen(axis) - 1
        If mRunFrom(r) > nextPlace Then n = n + (mRunFrom(r) - nextPlace)
        nextPlace = mRunTo(r) + 1
    Next r
    AlignRemoved = n
    If Not wanted Or n = 0 Then Exit Function
    ReDim places(1 To n)
    n = 0
    nextPlace = 1
    For r = mAxFirst(axis) To mAxFirst(axis) + mAxLen(axis) - 1
        For p = nextPlace To mRunFrom(r) - 1
            n = n + 1
            places(n) = p
        Next p
        nextPlace = mRunTo(r) + 1
    Next r
End Function

' The new places put in, in order, the same way.
Public Function AlignAdded(ByVal axis As Long, ByVal wanted As Boolean, ByRef places() As Long) As Long
    Dim r As Long, nextPlace As Long, p As Long, n As Long
    nextPlace = 1
    For r = mAxFirst(axis) To mAxFirst(axis) + mAxLen(axis) - 1
        If mRunNew(r) > nextPlace Then n = n + (mRunNew(r) - nextPlace)
        nextPlace = mRunNew(r) + (mRunTo(r) - mRunFrom(r)) + 1
    Next r
    AlignAdded = n
    If Not wanted Or n = 0 Then Exit Function
    ReDim places(1 To n)
    n = 0
    nextPlace = 1
    For r = mAxFirst(axis) To mAxFirst(axis) + mAxLen(axis) - 1
        For p = nextPlace To mRunNew(r) - 1
            n = n + 1
            places(n) = p
        Next p
        nextPlace = mRunNew(r) + (mRunTo(r) - mRunFrom(r)) + 1
    Next r
End Function

' An old span's ends now, as Excel moves a range: to the nearest of its
' places that still stand, so that what was put in inside it is inside it
' and what was taken out at its edge is not; False where none stands.
Private Function AxisSpan(ByVal axis As Long, ByVal lowPlace As Long, ByVal highPlace As Long, _
                          ByRef newLow As Long, ByRef newHigh As Long) As Boolean
    Dim first As Long, last As Long, r As Long, a As Long, b As Long, e As Long
    Dim low As Long, high As Long, middle As Long
    first = mAxFirst(axis)
    last = first + mAxLen(axis) - 1
    ' The first run that reaches lowPlace.
    low = first
    high = last + 1
    Do While low < high
        middle = (low + high) \ 2
        If mRunTo(middle) < lowPlace Then low = middle + 1 Else high = middle
    Loop
    If low > last Then Exit Function
    r = low
    a = mRunFrom(r)
    If lowPlace > a Then a = lowPlace
    ' The last run that begins at or before highPlace.
    low = first
    high = last + 1
    Do While low < high
        middle = (low + high) \ 2
        If mRunFrom(middle) <= highPlace Then low = middle + 1 Else high = middle
    Loop
    If low = first Then Exit Function
    r = low - 1
    b = mRunTo(r)
    If highPlace < b Then b = highPlace
    If a > b Then Exit Function
    ' A whole column's 1 and last row stay what they are.
    e = AlignNewOf(axis, b)
    If e = 0 Then e = mAxMax(axis)
    newLow = AlignNewOf(axis, a)
    If newLow = 0 Then Exit Function
    newHigh = e
    AxisSpan = True
End Function

' The axis that pairs the places given, ascending on both sides, and
' between two of them as many of the places there as both hold: heldOld
' and heldNew say how much a place holds, by the place, so that an empty
' row is paired with an empty one where the choice is free.
Private Function AxisFromPairs(ByRef pairOld() As Long, ByRef pairNew() As Long, ByVal pairs As Long, _
                               ByVal maxPlace As Long, ByRef heldOld() As Long, ByVal heldOldTop As Long, _
                               ByRef heldNew() As Long, ByVal heldNewTop As Long) As Long
    Dim axis As Long, i As Long
    Dim openFrom As Long, openTo As Long, openNew As Long
    Dim oldPlace As Long, newPlace As Long, here As Long
    Dim a As Long, b As Long, gapOld As Long, gapNew As Long, k As Long, top As Long, below As Long
    axis = NewAxis(maxPlace)
    openFrom = 1
    openTo = 0
    openNew = 1
    For i = 1 To pairs
        oldPlace = pairOld(i)
        newPlace = pairNew(i)
        here = openNew + (oldPlace - openFrom)
        If here = newPlace Then
            openTo = oldPlace
        Else
            ' The gap's places: openTo is the open run's last pair until
            ' the run closes.
            a = openTo + 1
            b = openNew + (openTo + 1 - openFrom)
            gapOld = oldPlace - a
            gapNew = newPlace - b
            k = gapOld
            If gapNew < k Then k = gapNew
            top = SplitGap(k, gapOld, gapNew, a, b, heldOld, heldOldTop, heldNew, heldNewTop)
            openTo = a + top - 1
            If openTo >= openFrom Then PushRun openFrom, openTo, openNew
            below = k - top
            openFrom = oldPlace - below
            openTo = oldPlace
            openNew = newPlace - below
        End If
    Next i
    PushRun openFrom, maxPlace, openNew
    AxisFromPairs = axis
End Function

Private Function HeldAt(ByRef held() As Long, ByVal heldTop As Long, ByVal place As Long) As Long
    If place <= heldTop Then HeldAt = held(place)
End Function

' How many of a gap's k pairs are taken from its top, the rest from its
' bottom: the split that leaves the fewest cells to say, the most from the
' top where it is even.
Private Function SplitGap(ByVal k As Long, ByVal gapOld As Long, ByVal gapNew As Long, _
                          ByVal a As Long, ByVal b As Long, ByRef heldOld() As Long, ByVal heldOldTop As Long, _
                          ByRef heldNew() As Long, ByVal heldNewTop As Long) As Long
    Dim cost As Double, best As Double
    Dim top As Long, i As Long, bestTop As Long
    If k = 0 Or k > LONG_GAP Then
        SplitGap = k
        Exit Function
    End If
    ' All from the bottom, then one more from the top at a time.
    For i = 0 To k - 1
        cost = cost + GapPair(gapOld - k + i, gapNew - k + i, a, b, heldOld, heldOldTop, heldNew, heldNewTop)
    Next i
    best = cost
    bestTop = 0
    For top = 1 To k
        i = top - 1
        cost = cost + GapPair(i, i, a, b, heldOld, heldOldTop, heldNew, heldNewTop) _
                    - GapPair(gapOld - k + i, gapNew - k + i, a, b, heldOld, heldOldTop, heldNew, heldNewTop)
        If cost <= best Then
            best = cost
            bestTop = top
        End If
    Next top
    SplitGap = bestTop
End Function

' What a pair of a gap's places costs: the more that either holds.
Private Function GapPair(ByVal i As Long, ByVal j As Long, ByVal a As Long, ByVal b As Long, _
                         ByRef heldOld() As Long, ByVal heldOldTop As Long, _
                         ByRef heldNew() As Long, ByVal heldNewTop As Long) As Long
    Dim x As Long, y As Long
    x = HeldAt(heldOld, heldOldTop, a + i)
    y = HeldAt(heldNew, heldNewTop, b + j)
    If x > y Then GapPair = x Else GapPair = y
End Function

' ---------------------------------------------------------------------
'  A formula moved by a sheet's moves
' ---------------------------------------------------------------------

' A formula's text as Excel rewrites it when the rows and columns of the
' sheets it names move. homeRows and homeCols are the axes of the formula's
' own sheet, 0 where that sheet is still; movedIndex answers another sheet's
' place in movedRows and movedCols by its name folded, and may be Nothing.
' False comes back where no reference is to a sheet that moved, the text
' then being what it was. A span of sheets, another workbook's reference,
' a Table's and a broken one stay as they stand.
Public Function AlignMovedFormula(ByVal formulaText As String, ByVal homeRows As Long, ByVal homeCols As Long, _
                                  ByVal movedIndex As Object, ByRef movedRows() As Long, ByRef movedCols() As Long, _
                                  ByRef outText As String) As Boolean
    Dim refs() As FormulaRef
    Dim cnt As Long, i As Long, p As Long, k As Long
    Dim rowsAxis As Long, colsAxis As Long
    Dim found As Boolean, moves As Boolean
    Dim folded As String
    outText = ""
    cnt = VLA_Refers.RefersScan(formulaText, refs)
    p = 1
    For i = 1 To cnt
        moves = False
        If Len(refs(i).PartShape) > 0 Then
            Select Case refs(i).Kind
            Case "cell", "range", "column", "row", "spill"
                If Len(refs(i).SheetName) = 0 Then
                    If homeRows > 0 Then
                        rowsAxis = homeRows
                        colsAxis = homeCols
                        moves = True
                    End If
                ElseIf Not movedIndex Is Nothing Then
                    folded = VLA_Identity.Fold(refs(i).SheetName)
                    If movedIndex.Exists(folded) Then
                        k = movedIndex(folded)
                        rowsAxis = movedRows(k)
                        colsAxis = movedCols(k)
                        moves = True
                    End If
                End If
            End Select
        End If
        If moves Then
            outText = outText & Mid$(formulaText, p, refs(i).PartPos - p) & MovedPart(refs(i), rowsAxis, colsAxis)
            If refs(i).Kind = "spill" Then outText = outText & "#"
            p = refs(i).Pos + refs(i).Span
            found = True
        End If
    Next i
    If found Then
        outText = outText & Mid$(formulaText, p)
        AlignMovedFormula = True
    End If
End Function

' A reference's part with numbers as it reads once the rows and columns
' have moved, its marks kept; #REF! where nothing it named still stands.
Private Function MovedPart(ByRef r As FormulaRef, ByVal rowsAxis As Long, ByVal colsAxis As Long) As String
    Dim r1 As Long, r2 As Long, c1 As Long, c2 As Long
    MovedPart = "#REF!"
    Select Case r.PartShape
    Case "cell"
        r1 = AlignNewOf(rowsAxis, r.Row1)
        c1 = AlignNewOf(colsAxis, r.Col1)
        If r1 > 0 And c1 > 0 Then
            MovedPart = Mark(r.ColAbs1) & VLA_Refers.RefersColumnLetters(c1) & Mark(r.RowAbs1) & CStr(r1)
        End If
    Case "range"
        If MovedEnds(rowsAxis, r.Row1, r.Row2, r1, r2) Then
            If MovedEnds(colsAxis, r.Col1, r.Col2, c1, c2) Then
                MovedPart = Mark(r.ColAbs1) & VLA_Refers.RefersColumnLetters(c1) & Mark(r.RowAbs1) & CStr(r1) & ":" & _
                            Mark(r.ColAbs2) & VLA_Refers.RefersColumnLetters(c2) & Mark(r.RowAbs2) & CStr(r2)
            End If
        End If
    Case "column"
        If MovedEnds(colsAxis, r.Col1, r.Col2, c1, c2) Then
            MovedPart = Mark(r.ColAbs1) & VLA_Refers.RefersColumnLetters(c1) & ":" & _
                        Mark(r.ColAbs2) & VLA_Refers.RefersColumnLetters(c2)
        End If
    Case "row"
        If MovedEnds(rowsAxis, r.Row1, r.Row2, r1, r2) Then
            MovedPart = Mark(r.RowAbs1) & CStr(r1) & ":" & Mark(r.RowAbs2) & CStr(r2)
        End If
    End Select
End Function

Private Function Mark(ByVal isAbs As Boolean) As String
    If isAbs Then Mark = "$" Else Mark = ""
End Function

' Both ends of a range moved together, each end given back to the end that
' wrote it, so that a range written backwards stays so.
Private Function MovedEnds(ByVal axis As Long, ByVal a As Long, ByVal b As Long, _
                           ByRef newA As Long, ByRef newB As Long) As Boolean
    Dim x As Long, y As Long
    If a <= b Then
        If AxisSpan(axis, a, b, x, y) Then
            newA = x
            newB = y
            MovedEnds = True
        End If
    Else
        If AxisSpan(axis, b, a, x, y) Then
            newA = y
            newB = x
            MovedEnds = True
        End If
    End If
End Function

' A formula's text with the places its references name left out: what an
' insertion does not change. Each is left as one character of code 0.
Public Function AlignSkeleton(ByVal formulaText As String) As String
    Dim refs() As FormulaRef
    Dim cnt As Long, i As Long, p As Long
    Dim outText As String
    cnt = VLA_Refers.RefersScan(formulaText, refs)
    p = 1
    For i = 1 To cnt
        If Len(refs(i).PartShape) > 0 Then
            outText = outText & Mid$(formulaText, p, refs(i).PartPos - p) & ChrW$(0)
            p = refs(i).Pos + refs(i).Span
        End If
    Next i
    AlignSkeleton = outText & Mid$(formulaText, p)
End Function

' ---------------------------------------------------------------------
'  Finding what stands in both versions
' ---------------------------------------------------------------------

' Where the rows and columns of a sheet went, from the cells of both
' versions as a row, a column and the id of what the cell holds, each in
' row order, 1 To its count. Columns first, by how much of what one holds
' another holds, whatever the rows did; then the rows, over the columns
' that stand in both.
Public Sub AlignSheet(ByRef oldRows() As Long, ByRef oldCols() As Long, ByRef oldIds() As Long, ByVal oldCount As Long, _
                      ByRef newRows() As Long, ByRef newCols() As Long, ByRef newIds() As Long, ByVal newCount As Long, _
                      ByRef rowsAxis As Long, ByRef colsAxis As Long)
    Dim bothOldRows() As Long, bothOldCols() As Long, bothOldIds() As Long
    Dim bothNewRows() As Long, bothNewCols() As Long, bothNewIds() As Long
    Dim i As Long, n As Long, m As Long, c As Long
    colsAxis = AlignColumns(oldRows, oldCols, oldIds, oldCount, newRows, newCols, newIds, newCount)
    ReDim bothOldRows(1 To oldCount + 1)
    ReDim bothOldCols(1 To oldCount + 1)
    ReDim bothOldIds(1 To oldCount + 1)
    For i = 1 To oldCount
        c = AlignNewOf(colsAxis, oldCols(i))
        If c > 0 Then
            n = n + 1
            bothOldRows(n) = oldRows(i)
            bothOldCols(n) = c
            bothOldIds(n) = oldIds(i)
        End If
    Next i
    ReDim bothNewRows(1 To newCount + 1)
    ReDim bothNewCols(1 To newCount + 1)
    ReDim bothNewIds(1 To newCount + 1)
    For i = 1 To newCount
        If AlignOldOf(colsAxis, newCols(i)) > 0 Then
            m = m + 1
            bothNewRows(m) = newRows(i)
            bothNewCols(m) = newCols(i)
            bothNewIds(m) = newIds(i)
        End If
    Next i
    rowsAxis = AlignRows(bothOldRows, bothOldCols, bothOldIds, n, bothNewRows, bothNewCols, bothNewIds, m)
End Sub

' The rows alone, every column where it was: the second thing VLA_Diff
' weighs when AlignSheet moved both.
Public Function AlignRows(ByRef oldRows() As Long, ByRef oldCols() As Long, ByRef oldIds() As Long, ByVal oldCount As Long, _
                          ByRef newRows() As Long, ByRef newCols() As Long, ByRef newIds() As Long, ByVal newCount As Long) As Long
    StartLines oldCount + newCount
    RowLines oldRows, oldCols, oldIds, oldCount
    mLa = mLines
    RowLines newRows, newCols, newIds, newCount
    mLb = mLines - mLa
    PairLines False
    AlignRows = AxisOfPairs(ALIGN_MAX_ROW)
End Function

' The columns, by what they hold and not by the rows they hold it on.
Private Function AlignColumns(ByRef oldRows() As Long, ByRef oldCols() As Long, ByRef oldIds() As Long, ByVal oldCount As Long, _
                              ByRef newRows() As Long, ByRef newCols() As Long, ByRef newIds() As Long, ByVal newCount As Long) As Long
    StartLines oldCount + newCount
    ColumnLines oldCols, oldIds, oldCount
    mLa = mLines
    ColumnLines newCols, newIds, newCount
    mLb = mLines - mLa
    PairLines True
    AlignColumns = AxisOfPairs(ALIGN_MAX_COLUMN)
End Function

Private Sub StartLines(ByVal cellCount As Long)
    mLines = 0
    mCells = 0
    mLa = 0
    mLb = 0
    ReDim mLineAt(1 To cellCount + 1)
    ReDim mLineWhole(1 To cellCount + 1)
    ReDim mLineFirst(1 To cellCount + 1)
    ReDim mLineLen(1 To cellCount + 1)
    ReDim mCellPlace(1 To cellCount + 1)
    ReDim mCellId(1 To cellCount + 1)
    Set mWholeOf = CreateObject("Scripting.Dictionary")
    mWholeOf.CompareMode = vbBinaryCompare
    mWholes = 0
End Sub

' A number for a line's lanes: lines that hold the same have the same.
Private Function WholeOfLanes(ByVal aHigh As Long, ByVal aLow As Long, ByVal bHigh As Long, ByVal bLow As Long) As Long
    Dim key As String
    key = CStr(aHigh) & "." & CStr(aLow) & "." & CStr(bHigh) & "." & CStr(bLow)
    If mWholeOf.Exists(key) Then
        WholeOfLanes = mWholeOf(key)
    Else
        mWholes = mWholes + 1
        mWholeOf(key) = mWholes
        WholeOfLanes = mWholes
    End If
End Function

' One side's rows as lines: each row that holds something, its cells by
' column.
Private Sub RowLines(ByRef rowsIn() As Long, ByRef colsIn() As Long, ByRef idsIn() As Long, ByVal n As Long)
    Dim i As Long, cur As Long
    Dim aHigh As Long, aLow As Long, bHigh As Long, bLow As Long
    cur = 0
    For i = 1 To n
        If cur = 0 Then
            cur = NewLine(rowsIn(i))
            LanesStart aHigh, aLow, bHigh, bLow
        ElseIf mLineAt(cur) <> rowsIn(i) Then
            mLineWhole(cur) = WholeOfLanes(aHigh, aLow, bHigh, bLow)
            cur = NewLine(rowsIn(i))
            LanesStart aHigh, aLow, bHigh, bLow
        End If
        mCells = mCells + 1
        mCellPlace(mCells) = colsIn(i)
        mCellId(mCells) = idsIn(i)
        mLineLen(cur) = mLineLen(cur) + 1
        LanesUnit aHigh, aLow, bHigh, bLow, colsIn(i)
        LanesUnit aHigh, aLow, bHigh, bLow, idsIn(i) \ 65536
        LanesUnit aHigh, aLow, bHigh, bLow, idsIn(i) And 65535
    Next i
    If cur > 0 Then mLineWhole(cur) = WholeOfLanes(aHigh, aLow, bHigh, bLow)
End Sub

Private Function NewLine(ByVal place As Long) As Long
    mLines = mLines + 1
    mLineAt(mLines) = place
    mLineFirst(mLines) = mCells + 1
    mLineLen(mLines) = 0
    mLineWhole(mLines) = 0
    NewLine = mLines
End Function

' One side's columns as lines: each column that holds something, the whole
' of it everything it holds from the top down, and its cells the smallest
' numbers among what it holds, which are as good a sample as any and the
' same ones for two columns that hold the same.
Private Sub ColumnLines(ByRef colsIn() As Long, ByRef idsIn() As Long, ByVal n As Long)
    Dim slot() As Long, startOf() As Long, filled() As Long, held() As Long, keep() As Long
    Dim i As Long, c As Long, cur As Long, j As Long, k As Long
    Dim id As Long, keptN As Long, low As Long, high As Long, middle As Long
    Dim aHigh As Long, aLow As Long, bHigh As Long, bLow As Long
    Dim topColumn As Long
    If n = 0 Then Exit Sub
    For i = 1 To n
        If colsIn(i) > topColumn Then topColumn = colsIn(i)
    Next i
    ' How many cells each column holds, and where its cells begin once
    ' they are laid column by column.
    ReDim slot(0 To topColumn)
    For i = 1 To n
        slot(colsIn(i)) = slot(colsIn(i)) + 1
    Next i
    ReDim startOf(0 To topColumn + 1)
    ReDim filled(0 To topColumn)
    k = 1
    For c = 1 To topColumn
        startOf(c) = k
        k = k + slot(c)
    Next c
    startOf(topColumn + 1) = k
    ReDim held(1 To n)
    For i = 1 To n
        c = colsIn(i)
        held(startOf(c) + filled(c)) = idsIn(i)
        filled(c) = filled(c) + 1
    Next i
    ReDim keep(1 To KEPT_NUMBERS + 1)
    For c = 1 To topColumn
        If slot(c) > 0 Then
            cur = NewLine(c)
            LanesStart aHigh, aLow, bHigh, bLow
            keptN = 0
            For j = startOf(c) To startOf(c + 1) - 1
                id = held(j)
                LanesUnit aHigh, aLow, bHigh, bLow, id \ 65536
                LanesUnit aHigh, aLow, bHigh, bLow, id And 65535
                ' Into the kept, in the order of the numbers, each once.
                If keptN = KEPT_NUMBERS Then
                    If Not NumberBelow(id, keep(KEPT_NUMBERS)) Then id = 0
                End If
                If id > 0 Then
                    low = 1
                    high = keptN + 1
                    Do While low < high
                        middle = (low + high) \ 2
                        If NumberBelow(keep(middle), id) Then low = middle + 1 Else high = middle
                    Loop
                    If low <= keptN Then
                        If keep(low) = id Then id = 0
                    End If
                    If id > 0 Then
                        If keptN < KEPT_NUMBERS Then keptN = keptN + 1
                        For k = keptN To low + 1 Step -1
                            keep(k) = keep(k - 1)
                        Next k
                        keep(low) = id
                    End If
                End If
            Next j
            mLineWhole(cur) = WholeOfLanes(aHigh, aLow, bHigh, bLow)
            For k = 1 To keptN
                mCells = mCells + 1
                mCellPlace(mCells) = 0
                mCellId(mCells) = keep(k)
            Next k
            mLineLen(cur) = keptN
        End If
    Next c
End Sub

' The axis the pairs make, each pair the places of its two lines.
Private Function AxisOfPairs(ByVal maxPlace As Long) As Long
    Dim heldOld() As Long, heldNew() As Long, pairOld() As Long, pairNew() As Long
    Dim i As Long, pairs As Long, topOld As Long, topNew As Long
    If mLa > 0 Then topOld = mLineAt(mLa)
    If mLb > 0 Then topNew = mLineAt(mLa + mLb)
    ReDim heldOld(0 To topOld)
    ReDim heldNew(0 To topNew)
    For i = 1 To mLa
        heldOld(mLineAt(i)) = mLineLen(i)
    Next i
    For i = 1 To mLb
        heldNew(mLineAt(mLa + i)) = mLineLen(mLa + i)
    Next i
    ReDim pairOld(1 To mLa + 1)
    ReDim pairNew(1 To mLa + 1)
    For i = 1 To mLa
        If mPairOf(i) > 0 Then
            pairs = pairs + 1
            pairOld(pairs) = mLineAt(i)
            pairNew(pairs) = mLineAt(mLa + mPairOf(i))
        End If
    Next i
    AxisOfPairs = AxisFromPairs(pairOld, pairNew, pairs, maxPlace, heldOld, topOld, heldNew, topNew)
End Function

' How many contents two lines share. A row's cells are by column, and a
' cell is shared where both hold the same in one column; a column's are
' its kept numbers in their order, and one is shared where both keep it.
Private Function SharedCells(ByVal lineA As Long, ByVal lineB As Long, ByVal byNumber As Boolean) As Long
    Dim i As Long, j As Long, endA As Long, endB As Long, n As Long
    i = mLineFirst(lineA)
    endA = i + mLineLen(lineA)
    j = mLineFirst(lineB)
    endB = j + mLineLen(lineB)
    If byNumber Then
        Do While i < endA And j < endB
            If mCellId(i) = mCellId(j) Then
                n = n + 1
                i = i + 1
                j = j + 1
            ElseIf NumberBelow(mCellId(i), mCellId(j)) Then
                i = i + 1
            Else
                j = j + 1
            End If
        Loop
    Else
        Do While i < endA And j < endB
            If mCellPlace(i) = mCellPlace(j) Then
                If mCellId(i) = mCellId(j) Then n = n + 1
                i = i + 1
                j = j + 1
            ElseIf mCellPlace(i) < mCellPlace(j) Then
                i = i + 1
            Else
                j = j + 1
            End If
        Loop
    End If
    SharedCells = n
End Function

' The lines that stand in both, into mPairOf: those alike at the two ends;
' between them, those that stand once in each version and are alike, the
' most that keep their order; and between those, the pairing under which
' the most cells are the same.
Private Sub PairLines(ByVal byNumber As Boolean)
    Dim stackA0() As Long, stackA1() As Long, stackB0() As Long, stackB1() As Long
    Dim depth As Long, room As Long
    Dim a0 As Long, a1 As Long, b0 As Long, b1 As Long
    Dim anchors As Long, k As Long, i As Long, j As Long, x As Long, y As Long
    ReDim mPairOf(0 To mLa + 1)
    ReDim mSeenStamp(0 To mWholes + 1)
    ReDim mSeenCountA(0 To mWholes + 1)
    ReDim mSeenCountB(0 To mWholes + 1)
    ReDim mSeenAtB(0 To mWholes + 1)
    mStamp = 0
    room = 64
    ReDim stackA0(1 To room)
    ReDim stackA1(1 To room)
    ReDim stackB0(1 To room)
    ReDim stackB1(1 To room)
    ' A stretch is the old lines a0 To a1 - 1 and the new b0 To b1 - 1.
    depth = 1
    stackA0(1) = 1
    stackA1(1) = mLa + 1
    stackB0(1) = 1
    stackB1(1) = mLb + 1
    Do While depth > 0
        a0 = stackA0(depth)
        a1 = stackA1(depth)
        b0 = stackB0(depth)
        b1 = stackB1(depth)
        depth = depth - 1
        Do While a0 < a1 And b0 < b1
            If mLineWhole(a0) <> mLineWhole(mLa + b0) Then Exit Do
            mPairOf(a0) = b0
            a0 = a0 + 1
            b0 = b0 + 1
        Loop
        Do While a0 < a1 And b0 < b1
            If mLineWhole(a1 - 1) <> mLineWhole(mLa + b1 - 1) Then Exit Do
            a1 = a1 - 1
            b1 = b1 - 1
            mPairOf(a1) = b1
        Loop
        If a0 < a1 And b0 < b1 Then
            anchors = OnceInEach(a0, a1, b0, b1)
            If anchors = 0 Then
                Closest a0, a1, b0, b1, byNumber
            Else
                If depth + anchors + 1 > room Then
                    room = (depth + anchors + 1) * 2
                    ReDim Preserve stackA0(1 To room)
                    ReDim Preserve stackA1(1 To room)
                    ReDim Preserve stackB0(1 To room)
                    ReDim Preserve stackB1(1 To room)
                End If
                i = a0
                j = b0
                For k = 1 To anchors
                    x = mAnchorA(k)
                    y = mAnchorB(k)
                    mPairOf(x) = y
                    depth = depth + 1
                    stackA0(depth) = i
                    stackA1(depth) = x
                    stackB0(depth) = j
                    stackB1(depth) = y
                    i = x + 1
                    j = y + 1
                Next k
                depth = depth + 1
                stackA0(depth) = i
                stackA1(depth) = a1
                stackB0(depth) = j
                stackB1(depth) = b1
            End If
        End If
    Loop
End Sub

' The lines of a stretch found exactly once on each side and alike, the
' longest run of them that ascends on both: how many, their places in
' mAnchorA and mAnchorB.
Private Function OnceInEach(ByVal a0 As Long, ByVal a1 As Long, ByVal b0 As Long, ByVal b1 As Long) As Long
    Dim bothA() As Long, bothB() As Long, piles() As Long, before() As Long
    Dim i As Long, j As Long, w As Long, both As Long, k As Long
    Dim low As Long, high As Long, middle As Long, pilesN As Long
    mStamp = mStamp + 1
    For i = a0 To a1 - 1
        w = mLineWhole(i)
        If mSeenStamp(w) <> mStamp Then
            mSeenStamp(w) = mStamp
            mSeenCountA(w) = 0
            mSeenCountB(w) = 0
        End If
        mSeenCountA(w) = mSeenCountA(w) + 1
    Next i
    For j = b0 To b1 - 1
        w = mLineWhole(mLa + j)
        If mSeenStamp(w) = mStamp Then
            mSeenCountB(w) = mSeenCountB(w) + 1
            mSeenAtB(w) = j
        End If
    Next j
    ReDim bothA(1 To a1 - a0)
    ReDim bothB(1 To a1 - a0)
    For i = a0 To a1 - 1
        w = mLineWhole(i)
        If mSeenCountA(w) = 1 And mSeenCountB(w) = 1 Then
            both = both + 1
            bothA(both) = i
            bothB(both) = mSeenAtB(w)
        End If
    Next i
    If both = 0 Then Exit Function
    ' The longest ascending run of the second, by patience: the last of
    ' each pile, and what stood on the pile before when each was laid.
    ReDim piles(1 To both)
    ReDim before(1 To both)
    For k = 1 To both
        j = bothB(k)
        low = 1
        high = pilesN + 1
        Do While low < high
            middle = (low + high) \ 2
            If bothB(piles(middle)) < j Then low = middle + 1 Else high = middle
        Loop
        If low > 1 Then before(k) = piles(low - 1) Else before(k) = 0
        If low = pilesN + 1 Then pilesN = pilesN + 1
        piles(low) = k
    Next k
    ReDim mAnchorA(1 To pilesN)
    ReDim mAnchorB(1 To pilesN)
    k = piles(pilesN)
    For i = pilesN To 1 Step -1
        mAnchorA(i) = bothA(k)
        mAnchorB(i) = bothB(k)
        k = before(k)
    Next i
    OnceInEach = pilesN
End Function

' A stretch with nothing found once on each side: the pairing, in order,
' under which the most cells are the same, two lines a pair only where at
' least half of what the fuller holds is the same. The first with the
' first, the second with the second, where that does as well.
Private Sub Closest(ByVal a0 As Long, ByVal a1 As Long, ByVal b0 As Long, ByVal b1 As Long, ByVal byNumber As Boolean)
    Dim scores() As Long, best() As Long
    Dim m As Long, n As Long, w As Long, i As Long, j As Long
    Dim widest As Long, s As Long, v As Long, across As Long
    m = a1 - a0
    n = b1 - b0
    widest = 1
    For i = a0 To a1 - 1
        If mLineLen(i) > widest Then widest = mLineLen(i)
    Next i
    For j = b0 To b1 - 1
        If mLineLen(mLa + j) > widest Then widest = mLineLen(mLa + j)
    Next j
    If CDbl(m) * CDbl(n) * CDbl(widest) > PAIR_WORK Then Exit Sub
    ReDim scores(0 To m * n)
    For i = 0 To m - 1
        For j = 0 To n - 1
            scores(i * n + j) = PairScore(a0 + i, mLa + b0 + j, byNumber)
        Next j
    Next i
    w = n + 1
    ReDim best(0 To (m + 1) * w)
    For i = m - 1 To 0 Step -1
        For j = n - 1 To 0 Step -1
            v = scores(i * n + j) + best((i + 1) * w + j + 1)
            If best((i + 1) * w + j) > v Then v = best((i + 1) * w + j)
            If best(i * w + j + 1) > v Then v = best(i * w + j + 1)
            best(i * w + j) = v
        Next j
    Next i
    If m = n Then
        For i = 0 To m - 1
            across = across + scores(i * n + i)
        Next i
        If across >= best(0) Then
            For i = 0 To m - 1
                If scores(i * n + i) > 0 Then mPairOf(a0 + i) = b0 + i
            Next i
            Exit Sub
        End If
    End If
    i = 0
    j = 0
    Do While i < m And j < n
        s = scores(i * n + j)
        If s > 0 And best(i * w + j) = s + best((i + 1) * w + j + 1) Then
            mPairOf(a0 + i) = b0 + j
            i = i + 1
            j = j + 1
        ElseIf best(i * w + j) = best((i + 1) * w + j) Then
            i = i + 1
        Else
            j = j + 1
        End If
    Loop
End Sub

' What a pair of lines scores: what they share, where that is at least
' half of what the fuller holds.
Private Function PairScore(ByVal lineA As Long, ByVal lineB As Long, ByVal byNumber As Boolean) As Long
    Dim n As Long, fuller As Long
    n = SharedCells(lineA, lineB, byNumber)
    fuller = mLineLen(lineA)
    If mLineLen(lineB) > fuller Then fuller = mLineLen(lineB)
    If 2 * n >= fuller Then PairScore = n
End Function
