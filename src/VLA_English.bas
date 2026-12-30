Attribute VB_Name = "VLA_English"
Option Explicit
Option Private Module
Public Const VLA_ENGLISH_VERSION As String = "LE.12"
' LE.12 (found at slice 2): a phrasebook names its own words that negate,
' (negating-word "nunca"), one word a declaration. The loader
' (VLA_SentenceEngine.DispatchVocabForm) hands each to RegisterNegatingWord,
' which keeps it in mNegatingOwn until the grammar is reset;
' NegatingOwnInto hands the words back, and NegatesHereInto answers for a
' word of the table below, a word so declared, or a phrasebook's word for
' one of the table's (keyword-alias "nicht" "not"). The table stays
' English's alone, and tools\export_words.ps1 carries it as before. And
' the words a phrasebook gave a canonical spelling can be listed
' (KeywordAliasesInto, over mKeywordAliasWords, a Collection being unable
' to list its keys), as the port lists them. And StrayCharHint holds one
' hint under a key that is no character, "apostrophe-in-word", which the
' tokenizer asks for by name. The three that read what a load left are
' Subs, which no formula in a cell can call. Nothing in the reference asks
' them yet but TestLe12OwnNegatingWords and TestLe12Seams: the second
' reading is the port's until the reference has its copy.
' LE.12 (slice 2): IsNegatingWord, the words that negate, take away, forbid
' or take back. The second reading of a refused sentence (the port's
' core\src\english\tutor.rs; the reference's copy follows it) takes none of
' them out, reads none as another word, and reads no other word as one:
' "Never delete sheet Data." less its first word is its opposite. Nothing
' in the reference calls the table yet; tools\export_words.ps1 carries it
' to the port as it carries every table here, and TestLe12NegatingWords
' (VLA_Tests_Grammar) holds its members.
' SEC.35: the module says Option Private Module, which keeps its functions
' out of Excel's lists and closes nothing by itself. A formula in a cell
' can still call its public functions by name; each reaches nothing
' outside its arguments and keeps nothing, which
' tools\check_sec35_cell_callers.ps1 holds.
' LX.14: SlotDesc describes a function phrase's value ("value"), the
' innermost one, for the refusal of a phrase that stops partway.
' LX5.2: BETA_ROADMAP.md's LX.5, phase 2 - the physical split. Every
' procedure that touches the shared rule-store state (grammar
' registration, the DCG matcher, G-RENDER, statement/condition/
' expression parsing, vocabulary-file loading, sub-assembly bookkeeping,
' diagnostics, and the Public front door itself - EnglishToVla drives
' the parse loop directly, so it was never separable from the engine it
' orchestrates) moved to the new VLA_SentenceEngine.bas. A direct
' variable-usage audit - every one of this file's ~65 module-level
' Private Collections, checked against every one of its 216 procedures -
' found the two sides were NOT separable along the "grammar sections"
' this file used to be organized into: mPatItems alone was touched
' directly from 13 different regions spanning the whole file. So the
' real, honest boundary is smaller than first estimated: only the
' twelve procedures below never touch shared state at all (pure
' functions of their own parameters), plus this file's own LX5.1
' keyword-alias mechanism. Everything else genuinely IS the language-
' neutral engine LX.5 set out to isolate; this file is what's left once
' it's isolated.
' Public API today: NumberWord/OrdinalWord/ExprOpWord/IsExprOpWord/
' IsNoiseWord/IsDroppedWord/SkipArticles/IsColorWord/SlotDesc/
' StrayCharHint (this language's own vocabulary tables and teaching
' prose - the "data" LX.1's audit already named) and
' RegisterKeywordAlias/CanonicalizeStructuralWords (LX5.1's own seam - a
' phrasebook's (keyword-alias "si" "if") directive resolves here).
' Every one of the ~200 moved procedures kept its exact Public/Private
' visibility and its exact name; VBA resolves an unqualified Public
' call project-wide regardless of which module hosts it, so no caller
' anywhere in the project (VLA_Browser.bas, VLA_IDE.bas, the test
' suite) needed to change. Comments elsewhere in this project citing
' "VLA_English.bas" for a now-relocated mechanism (CandidateShapeOk,
' FindRenderRule, ClickHandlerSlug, MatchRefToken, and others) are
' historically accurate about where that code was WRITTEN, not about
' where it lives today - not swept in this pass; a future static check
' could catch the drift the way F.15 already catches the module-
' manifest one.

Public mKeywordAlias As Collection ' LX5.1: folded surface word -> canonical
                                   ' English spelling, populated only by a
                                   ' phrasebook's (keyword-alias ...)
                                   ' directive; see CanonicalizeStructuralWords
Public mNegatingOwn As Collection  ' LE.12: the words the loaded phrasebooks
                                   ' say negate in their own language, folded,
                                   ' each its own key, populated only by a
                                   ' phrasebook's (negating-word ...)
                                   ' directive; see NegatesHereInto
Public mKeywordAliasWords As Collection ' LE.12: the surface words of
                                   ' mKeywordAlias, each once and its own
                                   ' key, in the order they were first
                                   ' declared; see KeywordAliasesInto


Public Function ExprOpWord(ByVal opSym As String) As String
    Select Case opSym
        Case "+": ExprOpWord = "plus"
        Case "-": ExprOpWord = "minus"
        Case "*": ExprOpWord = "times"
        Case "/": ExprOpWord = "divided by"
        Case "&": ExprOpWord = "joined with"
        Case "=": ExprOpWord = "equals"
        Case "<>": ExprOpWord = "does not equal"
        Case "<": ExprOpWord = "is less than"
        Case ">": ExprOpWord = "is greater than"
        Case "<=": ExprOpWord = "is at most"
        Case ">=": ExprOpWord = "is at least"
    End Select
End Function

' Words the expression parser treats as operators: a literal from this
' set directly after an {x:expr} or {x:cond} slot is unreachable, because
' the expression will consume it. (The column-A class of bug: a rule
' that can never match, discoverable only by accident.)
Public Function IsExprOpWord(ByVal w As String) As Boolean
    Select Case w
        Case "plus", "minus", "times", "divided", "multiplied", "joined", "followed"
            IsExprOpWord = True
    End Select
End Function

' Words stripped from PATTERNS at registration (rule authors may
' write any of these; they never match as literals).
Public Function IsNoiseWord(ByVal w As String) As Boolean
    IsNoiseWord = (w = "the" Or w = "a" Or w = "an" Or w = "please")
End Function

' Words dropped from INPUT at tokenize time. Deliberately narrower:
' "the" and "please" can never be references, but "a"/"an" can be
' (column A!), so those survive as tokens and are skipped by the
' matcher only where grammar words are expected.
Public Function IsDroppedWord(ByVal w As String) As Boolean
    IsDroppedWord = (w = "the" Or w = "please")
End Function

' Advance past articles where a grammar word (not a reference) is
' expected: before literals and structural keywords.
Public Sub SkipArticles(toks() As String, ByRef p As Long)
    Do While TokAt(toks, p) = "a" Or TokAt(toks, p) = "an"
        p = p + 1
    Loop
End Sub

' LX5.1: the language-neutrality seam. Rewrites any bare-word token a
' phrasebook has aliased (RegisterKeywordAlias, below) to its canonical
' English spelling, so ParseStmt/ParseCond/ParseExpr/ParsePrim/the
' Oxford-comma list logic - all of which only ever compare tokens
' against English spellings - never have to change to read a second
' language's control-flow words. Only IsWordTok tokens are candidates:
' a number token starts with a digit and a quoted-text token starts
' with Chr$(34), so neither is ever a key in mKeywordAlias and both
' pass through untouched, the same protection SkipArticles/IsNoiseWord
' already rely on. A no-op whenever no phrasebook has registered an
' alias - English's own load path never does - so this changes nothing
' for the shipped product until a language file asks for it.
Public Function CanonicalizeStructuralWords(toks() As String) As String()
    ' P-TOK: toks is now an array, assigned by VALUE (not by reference
    ' the way "Set x = coll" aliased the same Collection). Mutating
    ' toks in place and only THEN copying it out as the return value
    ' (rather than this function's own old order: alias first, mutate
    ' after) is required now - an early "CanonicalizeStructuralWords =
    ' toks" would snapshot a copy before any rewrite below applied.
    If mKeywordAlias.Count > 0 Then
        Dim i As Long, t As String, canon As Variant
        For i = 1 To UBound(toks)
            t = toks(i)
            If IsWordTok(t) Then
                canon = Empty
                On Error Resume Next
                canon = mKeywordAlias.Item(t)
                On Error GoTo 0
                If Not IsEmpty(canon) Then toks(i) = CStr(canon)   ' direct
                    ' write, was ReplaceAt's remove+re-add dance - only
                    ' needed for a Collection, which has no in-place Item set
            End If
        Next i
    End If
    CanonicalizeStructuralWords = toks
End Function

' The teaching half of the stray-character refusal: the symbols
' spreadsheet users reach for, mapped to the words the grammar knows.
Public Function StrayCharHint(ByVal c As String) As String
    Dim h As String
    Select Case c
        Case "+": h = "write 'plus' for addition"
        Case "*": h = "write 'times' for multiplication"
        Case "/": h = "write 'divided by' for division"
        ' G-PATH: EnTokenize is a context-free pass over raw
        ' characters - it has no way to know a {:path} slot was
        ' expected here, so this is the message anyone typing a real
        ' Windows path unquoted actually hits (MatchPathToken's own
        ' colon-lookahead refusal only catches the rarer backslash-
        ' free shape, since tokenization dies here first on any real
        ' one). Was falling through to Case Else's generic "put it in
        ' quotes" before this - true, but a bare backslash is common
        ' and specific enough now to earn its own, more direct hint.
        Case "\": h = "if this is a file path, put the WHOLE path in ""quotes"" (a period ends a sentence otherwise)"
        Case "=": h = "write 'is' (or 'equals') to compare, 'Set ... to ...' to assign"
        Case "<": h = "write 'is less than'"
        Case ">": h = "write 'is greater than'"
        Case "&": h = "write 'joined with' to combine text"
        Case "$": h = "write the plain number (or 'Format ... as currency.' for display)"
        Case ";": h = "end the sentence with '.' and start a new one"
        Case "(": h = "a VLA form must begin its row - start the cell with '(' to write VLA, or say it in words"
        Case ")": h = "a ')' without its form - VLA rows start with '(' at the first character"
        Case "'", ChrW$(8217): h = "for a spaced sheet name, attach the reference: 'Q1 Data'!A1 - otherwise use straight double quotes "" for text, and names without apostrophes"
        ' LE.12 (found at slice 2): an apostrophe directly after a letter
        ' or a digit stands inside a word ("Don't", "Bob's"), and the
        ' hint above, a spaced sheet's name, is no lesson for it. This
        ' key is no character: the tokenizer asks for it by name and
        ' puts the word, as it was written, at {word}.
        Case "apostrophe-in-word": h = "it is part of the word '{word}': write the words out in full (do not, cannot, it is), or put a name that has an apostrophe in straight double quotes, like ""Bob's Sheet"""
        Case ChrW$(8211), ChrW$(8212): h = "use a plain hyphen - (Word may have autocorrected it)"
        Case Else: h = "remove it, or put it inside ""quotes"" if it is part of a text value"
    End Select
    StrayCharHint = " - " & h
End Function

Public Function NumberWord(ByVal w As String) As String
    Select Case w
        Case "zero": NumberWord = "0"
        Case "one": NumberWord = "1"
        Case "two": NumberWord = "2"
        Case "three": NumberWord = "3"
        Case "four": NumberWord = "4"
        Case "five": NumberWord = "5"
        Case "six": NumberWord = "6"
        Case "seven": NumberWord = "7"
        Case "eight": NumberWord = "8"
        Case "nine": NumberWord = "9"
        Case "ten": NumberWord = "10"
        Case "eleven": NumberWord = "11"
        Case "twelve": NumberWord = "12"
        ' G8: thirteen..twenty - the rest of the bounded cardinal range.
        ' Safe at the tokenizer, unconditionally, unlike ordinals below:
        ' none of these thirteen words is claimed anywhere else in the
        ' vocab or the engine (checked before adding them), so there is
        ' no shipped idiom or pattern-literal for a blanket rewrite to
        ' collide with. Beyond twenty stays digits by doctrine.
        Case "thirteen": NumberWord = "13"
        Case "fourteen": NumberWord = "14"
        Case "fifteen": NumberWord = "15"
        Case "sixteen": NumberWord = "16"
        Case "seventeen": NumberWord = "17"
        Case "eighteen": NumberWord = "18"
        Case "nineteen": NumberWord = "19"
        Case "twenty": NumberWord = "20"
        Case Else: NumberWord = w
    End Select
End Function

' G8: ordinal words (first..twentieth), recognized only inside the
' expr grammar (ParsePrimCore), never at the tokenizer. "first" is
' safe here despite being reserved by mFnOf's "first of X" idiom: the
' call site only reaches this table after that check has already
' failed (either the word isn't "first"/"last", or it wasn't followed
' by "of"), so "first of found-items" is never at risk. Returns "" for
' anything unrecognized so the call site's Len() check doubles as the
' presence test.
Public Function OrdinalWord(ByVal w As String) As String
    Select Case w
        Case "first": OrdinalWord = "1"
        Case "second": OrdinalWord = "2"
        Case "third": OrdinalWord = "3"
        Case "fourth": OrdinalWord = "4"
        Case "fifth": OrdinalWord = "5"
        Case "sixth": OrdinalWord = "6"
        Case "seventh": OrdinalWord = "7"
        Case "eighth": OrdinalWord = "8"
        Case "ninth": OrdinalWord = "9"
        Case "tenth": OrdinalWord = "10"
        Case "eleventh": OrdinalWord = "11"
        Case "twelfth": OrdinalWord = "12"
        Case "thirteenth": OrdinalWord = "13"
        Case "fourteenth": OrdinalWord = "14"
        Case "fifteenth": OrdinalWord = "15"
        Case "sixteenth": OrdinalWord = "16"
        Case "seventeenth": OrdinalWord = "17"
        Case "eighteenth": OrdinalWord = "18"
        Case "nineteenth": OrdinalWord = "19"
        Case "twentieth": OrdinalWord = "20"
        Case Else: OrdinalWord = ""
    End Select
End Function

' METAVOCAB: the six recognized directive shapes, unchanged from the
' original loader - EXCEPT the final Else, which used to raise
' immediately and now tries one thing first (see ExpandVocabMacroCall).
' allowExpansion is False for anything already reached BY that
' expansion (a generator's own spliced output is fully expanded
' already - trying to expand it again would be pointless at best,
' and Substitute/ExpandMacros give no guarantee a second attempt is
' even a no-op) - only a form read straight from the file gets the
' one real attempt. depth guards nested (begin ...) splicing only (a
' generator whose own body contains another (begin ...), or one
' generator calling another) - it is NOT a macro-expansion budget;
' VLA.VlaExpandText's own toFixpoint:=True already expands to a
' stable form in ONE call, so nothing here ever re-expands anything.
' rowTag rides alongside startLine, inherited unchanged through every
' splice exactly the same way startLine already is, EXCEPT at-row
' itself (below), which is the only place it ever changes.
' LX5.1: registers one (keyword-alias "surface" "canonical") entry -
' surface is the language's own spelling, canonical must be one of the
' closed set of English structural words CanonicalizeStructuralWords'
' consumers already hardcode (if/repeat/until/times/while/for/each/in/
' stop/loop/increase/decrease/add/get/give/try/that/fails/when/clicked/
' create/define/done/otherwise/and/or/is/equals/greater/less/at/least/
' most/does/not/plus/minus/divided/joined/with/percent/of). Re-declaring
' the same surface word overwrites its earlier mapping rather than
' erroring, the same last-write-wins shape AddKeyed already uses
' elsewhere in this file, so a later phrasebook may correct an earlier
' one's choice without ceremony.
Public Sub RegisterKeywordAlias(ByVal surface As String, ByVal canonical As String)
    Dim k As String
    k = VLA_Identity.Fold(surface)
    On Error Resume Next
    mKeywordAlias.Remove k
    On Error GoTo 0
    mKeywordAlias.Add VLA_Identity.Fold(canonical), k
    ' LE.12: and the word itself, kept once, so that the aliases can be
    ' listed. A word declared again is refused by the collection, its key
    ' being there, and the refusal is passed over.
    If mKeywordAliasWords Is Nothing Then Set mKeywordAliasWords = New Collection
    On Error Resume Next
    mKeywordAliasWords.Add k, k
    On Error GoTo 0
End Sub

' LE.12 (found at slice 2): hands back the words the loaded phrasebooks gave
' a canonical spelling, and the word each stands for at the same place of
' the second list, in the order of the words' letters, as the port lists
' them (Grammar::keyword_aliases). What a word stands for is read under a
' handler and judged by what came back, never by Err. A Sub: it reads what
' a load left, and no formula in a cell can call a Sub (SEC.35).
Public Sub KeywordAliasesInto(ByRef surfaces As Collection, ByRef canonicals As Collection)
    Set surfaces = New Collection
    Set canonicals = New Collection
    If mKeywordAliasWords Is Nothing Then Exit Sub
    If mKeywordAlias Is Nothing Then Exit Sub
    Dim w As Variant, word As String, canon As String
    Dim i As Long, spot As Long
    For Each w In mKeywordAliasWords
        word = CStr(w)
        canon = ""
        On Error Resume Next
        canon = mKeywordAlias.Item(word)
        On Error GoTo 0
        If Len(canon) > 0 Then
            spot = 0
            For i = 1 To surfaces.Count
                If StrComp(word, CStr(surfaces.Item(i)), vbBinaryCompare) < 0 Then
                    spot = i
                    Exit For
                End If
            Next i
            If spot = 0 Then
                surfaces.Add word
                canonicals.Add canon
            Else
                surfaces.Add word, , spot
                canonicals.Add canon, , spot
            End If
        End If
    Next w
End Sub

' LE.12: registers one (negating-word "nunca") entry, the word folded. A
' word declared twice is kept once: the second Add is refused by the
' collection, its key being there, and the refusal is passed over.
Public Sub RegisterNegatingWord(ByVal word As String)
    Dim k As String
    k = VLA_Identity.Fold(word)
    If mNegatingOwn Is Nothing Then Set mNegatingOwn = New Collection
    On Error Resume Next
    mNegatingOwn.Add k, k
    On Error GoTo 0
End Sub

' LE.12: hands back the words the loaded phrasebooks have declared, in
' the order they were declared. A Sub, as KeywordAliasesInto is.
Public Sub NegatingOwnInto(ByRef words As Collection)
    Set words = New Collection
    If mNegatingOwn Is Nothing Then Exit Sub
    Dim v As Variant
    For Each v In mNegatingOwn
        words.Add CStr(v)
    Next v
End Sub

' LE.12: whether a word negates under the loaded phrasebooks, the word
' given folded: a word of English's table (IsNegatingWord), a word a
' phrasebook declared (negating-word), or a phrasebook's word for one of
' the table's (keyword-alias), which is rewritten to it before a rule is
' read. What is found is read from the collections' own answers, each
' asked under a handler, and never from Err. A Sub, as
' KeywordAliasesInto is.
Public Sub NegatesHereInto(ByVal w As String, ByRef negates As Boolean)
    negates = IsNegatingWord(w)
    If negates Then Exit Sub
    Dim v As Variant
    If Not mNegatingOwn Is Nothing Then
        For Each v In mNegatingOwn
            If CStr(v) = w Then negates = True: Exit Sub
        Next v
    End If
    If mKeywordAlias Is Nothing Then Exit Sub
    If mKeywordAlias.Count = 0 Then Exit Sub
    Dim canon As String
    canon = ""
    On Error Resume Next
    canon = mKeywordAlias.Item(w)
    On Error GoTo 0
    If Len(canon) > 0 Then negates = IsNegatingWord(canon)
End Sub

Public Function IsColorWord(ByVal s As String) As Boolean
    Select Case s
        Case "black", "white", "red", "green", "blue", "yellow", "magenta", "cyan"
            IsColorWord = True
    End Select
End Function

' LE.12: the words that negate ("not", "never"), take away ("without",
' "except"), forbid ("stop", "avoid") or take back ("undo", "cancel"), as a
' person types them: a contraction stands without its apostrophe, which the
' tokenizer takes for a quote. English's own, as every table here is; a
' dialect's are its phrasebook's to declare (RegisterNegatingWord, above),
' and NegatesHereInto reads both. A word too many costs an offer the tutor does
' not make; a word too few costs an offer that says the opposite.
Public Function IsNegatingWord(ByVal w As String) As Boolean
    Select Case w
        Case "not", "no", "never", "none", "neither", "nor", "nothing", "nobody", "nowhere", "cannot"
            IsNegatingWord = True
        Case "dont", "doesnt", "didnt", "cant", "wont", "isnt", "arent", "wasnt", "werent"
            IsNegatingWord = True
        Case "shouldnt", "wouldnt", "couldnt", "mustnt", "neednt", "hasnt", "havent", "hadnt"
            IsNegatingWord = True
        Case "without", "except", "excluding", "unless", "but"
            IsNegatingWord = True
        Case "stop", "avoid", "prevent", "cancel", "undo", "skip", "ignore", "omit", "exclude"
            IsNegatingWord = True
    End Select
End Function

Public Function SlotDesc(ByVal cat As String) As String
    Select Case cat
        Case "name", "var": SlotDesc = "a name (one word, like total)"
        Case "text": SlotDesc = "a reference (like B2 or ""Sheet1"")"
        Case "expr": SlotDesc = "a value (like 5, ""text"", or total plus 1)"
        ' LX.14: a function phrase's value - the innermost one, which binds
        ' before arithmetic, so its example is a single value.
        Case "value": SlotDesc = "a value (like 5, revenues, or cell B2)"
        Case "cond": SlotDesc = "a condition (like total is greater than 5)"
        ' G-PROLOG: the conditions sub-grammar. The example teaches the
        ' two shapes a first rule almost always needs - a Table row and
        ' a comparison - and the ", and" that joins them.
        Case "conditions": SlotDesc = "one or more conditions joined by "", and"" (like Staff lists the person as Name, and the level is at least the min)"
        ' G-PROLOG: a role noun, which IS the variable. Unquoted on
        ' purpose - quotes mark a constant in this grammar.
        Case "role": SlotDesc = "a role noun, one word and not quoted (like person or shift)"
        ' G-PROLOG: a relation's name, which is the predicate name itself.
        Case "relation": SlotDesc = "a relation name, one word and not quoted - hyphens join its parts (like can-cover)"
        ' G-PROLOG slice 2: the clause and question sub-grammars. Each
        ' example names the shapes a writer reaches for first.
        Case "clause": SlotDesc = "a rule or a fact (like a person can-cover a shift if Staff lists the person as Name, or ""Bob"" manages ""Carol"")"
        Case "question": SlotDesc = "a question (like who can-cover ""Night"", what ""Bob"" can-cover, or whether ""Bob"" can-cover ""Night"")"
        ' G2: the typed reference slots teach their shapes; quotes are
        ' always the named-thing escape hatch, so each says so.
        Case "range": SlotDesc = "a range (like A1:C50, B2, or Data!A1:B10 - quotes for a named range)"
        Case "cell": SlotDesc = "a cell (like B2 or Data!B2 - quotes for a named cell)"
        Case "column": SlotDesc = "a column letter (like C or AA)"
        Case "sheet": SlotDesc = "a sheet name (like Data)"
        Case "color": SlotDesc = "a color (like red or yellow - quotes for a code like ""#FF69B4"")"
        ' G-PATH: quotes aren't an escape hatch here, they're the
        ' normal case - a bare word is only accepted as a variable
        ' name (report-path), never as literal path text.
        Case "path": SlotDesc = "a quoted path (like ""C:\Reports\file.xlsx"" - always quoted, a bare period would end the sentence) or a variable name"
        ' G6: list-valued slots - one comma-separated description per
        ' item shape, Oxford comma required (the example text teaches
        ' it by using it).
        Case "text-list": SlotDesc = "a list of names, comma-separated (like Region, Product, and Date)"
        Case "range-list": SlotDesc = "a list of ranges, comma-separated (like A1:C50, B2, and Data!A1:B10)"
        Case "cell-list": SlotDesc = "a list of cells, comma-separated (like B2, C3, and D4)"
        Case "column-list": SlotDesc = "a list of column letters, comma-separated (like B, C, and F)"
        Case "sheet-list": SlotDesc = "a list of sheet names, comma-separated (like Data, Summary, and Notes)"
        Case "color-list": SlotDesc = "a list of colors, comma-separated (like red, green, and blue)"
        Case Else: SlotDesc = cat
    End Select
End Function
