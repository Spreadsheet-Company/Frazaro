; autoload_test.iss -- the program that tries the installer's reading of
; Excel's list of add-ins (autoload.iss, SEC.33). It installs nothing and
; changes nothing: its one event answers "no" to Setup starting, having
; first written what it found to a file.
;
; Pascal Script runs nowhere but inside a compiled Setup, so the only way
; to run the installer's rule is to compile one. This is the smallest:
; no file, no folder, no uninstaller, the same autoload.iss that
; Frazaro.iss includes.
;
; Run by tools\check_autoload_twin.ps1 -Run, which compiles it with ISCC
; into target\autoload, runs it over scripts\autoload.txt and reads its
; file. build_installer.ps1 requires that run before it builds an
; installer, so the rule cannot ship having failed a case.
;
;   autoload_test.exe /VERYSILENT /SUPPRESSMSGBOXES /cases=<file> /out=<file>
;       every case of the file; the last line written is "PASS <n> cases"
;       or "FAIL <m> of <n> cases", each failure a line before it.
;   ... /dry=uninstall /path=<the add-in> /folder=<Excel's folder of
;       add-ins> /temp=<the temporary folder> /out=<file>
;       the changes an uninstall of that add-in would make on this PC,
;       read from its registry and none of them made.
;   ... /dry=register /path=<the add-in> /folder=<...> /out=<file>
;       the same for an install's entry.
;   ... /dry=excel /out=<file>
;       whether an Excel is running, as the uninstaller asks it.
;
; Its exit code is 1 always, which is Setup's for "did not start": the
; file is the answer.

[Setup]
AppName=Frazaro auto-load rule test
AppVersion=0
CreateAppDir=no
Uninstallable=no
PrivilegesRequired=lowest
OutputBaseFilename=autoload_test

[Code]
#include "autoload.iss"

var
  Said: TArrayOfString;

procedure Say(const S: String);
var
  N: Integer;
begin
  N := GetArrayLength(Said);
  SetArrayLength(Said, N + 1);
  Said[N] := S;
end;

// The character of code N, by way of its UTF-8 bytes: Chr makes a byte
// and no more.
function TestChar(N: Integer): String;
var
  A: AnsiString;
begin
  if N < 128 then
  begin
    SetLength(A, 1);
    A[1] := Chr(N);
  end
  else if N < 2048 then
  begin
    SetLength(A, 2);
    A[1] := Chr(192 + N div 64);
    A[2] := Chr(128 + N mod 64);
  end
  else
  begin
    SetLength(A, 3);
    A[1] := Chr(224 + N div 4096);
    A[2] := Chr(128 + (N div 64) mod 64);
    A[3] := Chr(128 + N mod 64);
  end;
  Result := UTF8Decode(A);
end;

// A field with each {U+0041} made the character of that code.
function TestDecode(const S: String): String;
var
  I, N: Integer;
begin
  Result := '';
  I := 1;
  while I <= Length(S) do
  begin
    N := -1;
    if Copy(S, I, 3) = '{U+' then
      if Copy(S, I + 7, 1) = '}' then
        N := StrToIntDef('$' + Copy(S, I + 3, 4), -1);
    if N >= 0 then
    begin
      Result := Result + TestChar(N);
      I := I + 8;
    end
    else
    begin
      Result := Result + S[I];
      I := I + 1;
    end;
  end;
end;

// A line or a field of the cases without the blanks at its two ends, a
// blank being a character of code 32 or below. The test's own, and not
// the rule's AutoLoadTrim: a rule gone wrong must not be what reads the
// cases it is held to.
function TestTrim(const S: String): String;
var
  A, B: Integer;
begin
  A := 1;
  B := Length(S);
  while A <= B do
  begin
    if Ord(S[A]) > 32 then Break;
    A := A + 1;
  end;
  while B >= A do
  begin
    if Ord(S[B]) > 32 then Break;
    B := B - 1;
  end;
  Result := Copy(S, A, B - A + 1);
end;

// The fields of S, parted by Sep, each without the blanks at its ends.
function TestSplit(const S, Sep: String): TArrayOfString;
var
  Parts: TArrayOfString;
  Rest: String;
  P, N: Integer;
begin
  SetArrayLength(Parts, 0);
  Rest := S;
  repeat
    P := Pos(Sep, Rest);
    N := GetArrayLength(Parts);
    SetArrayLength(Parts, N + 1);
    if P > 0 then
    begin
      Parts[N] := TestTrim(Copy(Rest, 1, P - 1));
      Rest := Copy(Rest, P + 1, Length(Rest));
    end
    else
      Parts[N] := TestTrim(Rest);
  until P = 0;
  Result := Parts;
end;

// A list of values as the cases write it: - no value, # not a text.
procedure TestList(const S: String; var Kinds: TAutoLoadKinds; var Texts: TArrayOfString);
var
  Parts: TArrayOfString;
  I: Integer;
begin
  Parts := TestSplit(S, ';');
  SetArrayLength(Kinds, GetArrayLength(Parts));
  SetArrayLength(Texts, GetArrayLength(Parts));
  for I := 0 to GetArrayLength(Parts) - 1 do
  begin
    Texts[I] := '';
    if Parts[I] = '-' then
      Kinds[I] := AutoLoadAbsent
    else if Parts[I] = '#' then
      Kinds[I] := AutoLoadOther
    else
    begin
      Kinds[I] := AutoLoadText;
      Texts[I] := TestDecode(Parts[I]);
    end;
  end;
end;

// The places up to the last that holds a value: the absent ones at a
// list's end say nothing.
function TestCount(var Kinds: TAutoLoadKinds): Integer;
begin
  Result := GetArrayLength(Kinds);
  while Result > 0 do
  begin
    if Kinds[Result - 1] <> AutoLoadAbsent then Break;
    Result := Result - 1;
  end;
end;

function TestSame(var AKinds: TAutoLoadKinds; var ATexts: TArrayOfString; var BKinds: TAutoLoadKinds; var BTexts: TArrayOfString): Boolean;
var
  I, N: Integer;
begin
  Result := False;
  N := TestCount(AKinds);
  if N <> TestCount(BKinds) then Exit;
  for I := 0 to N - 1 do
  begin
    if AKinds[I] <> BKinds[I] then Exit;
    if AKinds[I] = AutoLoadText then
      if ATexts[I] <> BTexts[I] then Exit;
  end;
  Result := True;
end;

function TestShow(var Kinds: TAutoLoadKinds; var Texts: TArrayOfString): String;
var
  I, N: Integer;
begin
  N := TestCount(Kinds);
  if N = 0 then
  begin
    Result := '-';
    Exit;
  end;
  Result := '';
  for I := 0 to N - 1 do
  begin
    if I > 0 then Result := Result + ' ; ';
    if Kinds[I] = AutoLoadAbsent then
      Result := Result + '-'
    else if Kinds[I] = AutoLoadOther then
      Result := Result + '#'
    else
      Result := Result + Texts[I];
  end;
end;

// A plan's changes carried out on the list that was, one at a time, as
// AutoLoadRun would on the registry. After each, every entry the plan
// keeps must stand somewhere in the list, so that a run stopped at any
// line has lost no other add-in's entry; and at the end the list must be
// the list planned.
function TestChanges(var WasKinds: TAutoLoadKinds; var WasTexts: TArrayOfString; var Kinds: TAutoLoadKinds; var Texts: TArrayOfString; var Why: String): Boolean;
var
  Ops: TAutoLoadOps;
  J, I, M, At: Integer;
  Found: Boolean;
begin
  Result := False;
  SetArrayLength(Ops, 0);
  AutoLoadDiff('k', WasKinds, WasTexts, Kinds, Texts, Ops);
  for J := 0 to GetArrayLength(Ops) - 1 do
  begin
    At := -1;
    for I := 0 to GetArrayLength(WasKinds) - 1 do
      if AutoLoadSlotName(I) = Ops[J].Name then At := I;
    if At < 0 then
    begin
      Why := 'change ' + IntToStr(J + 1) + ' names no place of the list: ' + Ops[J].Name;
      Exit;
    end;
    if WasKinds[At] = AutoLoadOther then
    begin
      Why := 'change ' + IntToStr(J + 1) + ' touches a value that is not text';
      Exit;
    end;
    if Ops[J].Act = AutoLoadActWrite then
    begin
      WasKinds[At] := AutoLoadText;
      WasTexts[At] := Ops[J].Text;
    end
    else if Ops[J].Act = AutoLoadActDelete then
    begin
      WasKinds[At] := AutoLoadAbsent;
      WasTexts[At] := '';
    end
    else
    begin
      Why := 'change ' + IntToStr(J + 1) + ' is neither a write nor a delete';
      Exit;
    end;
    for I := 0 to GetArrayLength(Kinds) - 1 do
    begin
      if Kinds[I] = AutoLoadText then
      begin
        Found := False;
        for M := 0 to GetArrayLength(WasKinds) - 1 do
          if WasKinds[M] = AutoLoadText then
            if WasTexts[M] = Texts[I] then Found := True;
        if not Found then
        begin
          Why := 'after change ' + IntToStr(J + 1) + ' an entry to keep stands nowhere: ' + Texts[I];
          Exit;
        end;
      end;
    end;
  end;
  if not TestSame(WasKinds, WasTexts, Kinds, Texts) then
  begin
    Why := 'the changes made ' + TestShow(WasKinds, WasTexts);
    Exit;
  end;
  Result := True;
end;

// One case: True when the rule answers as the line says, else Why.
function TestCase(const Line: String; var Why: String): Boolean;
var
  F, Texts, WasTexts, WantTexts: TArrayOfString;
  Kinds, WasKinds, WantKinds: TAutoLoadKinds;
  Got: String;
  Slot, Want: Integer;
begin
  Result := False;
  F := TestSplit(Line, '|');
  if F[0] = 'target' then
  begin
    if GetArrayLength(F) <> 3 then
    begin
      Why := 'a target case has three fields';
      Exit;
    end;
    Got := AutoLoadTarget(TestDecode(F[1]));
    Why := 'got [' + Got + ']';
    Result := Got = TestDecode(F[2]);
  end
  else if F[0] = 'names' then
  begin
    if GetArrayLength(F) <> 5 then
    begin
      Why := 'a names case has five fields';
      Exit;
    end;
    if AutoLoadNames(TestDecode(F[1]), TestDecode(F[2]), TestDecode(F[3])) then Got := 'yes' else Got := 'no';
    Why := 'got ' + Got;
    if F[4] = 'yes' then
      Result := Got = 'yes'
    else if F[4] = 'no' then
      Result := Got = 'no'
    else
      Why := 'a names case ends in yes or no';
  end
  else if F[0] = 'plan' then
  begin
    if GetArrayLength(F) <> 5 then
    begin
      Why := 'a plan case has five fields';
      Exit;
    end;
    TestList(F[3], Kinds, Texts);
    TestList(F[3], WasKinds, WasTexts);
    TestList(F[4], WantKinds, WantTexts);
    AutoLoadPlan(Kinds, Texts, TestDecode(F[1]), TestDecode(F[2]));
    if not TestSame(Kinds, Texts, WantKinds, WantTexts) then
    begin
      Why := 'got ' + TestShow(Kinds, Texts);
      Exit;
    end;
    Result := TestChanges(WasKinds, WasTexts, Kinds, Texts, Why);
  end
  else if F[0] = 'slot' then
  begin
    if GetArrayLength(F) <> 5 then
    begin
      Why := 'a slot case has five fields';
      Exit;
    end;
    TestList(F[3], Kinds, Texts);
    Slot := AutoLoadSlot(Kinds, Texts, TestDecode(F[1]), TestDecode(F[2]));
    if F[4] = 'already' then Want := -1 else Want := StrToIntDef(F[4], -2);
    if Slot < 0 then Why := 'got already' else Why := 'got ' + IntToStr(Slot);
    Result := Slot = Want;
  end
  else if F[0] = 'place' then
  begin
    if GetArrayLength(F) <> 3 then
    begin
      Why := 'a place case has three fields';
      Exit;
    end;
    Got := AutoLoadSlotName(StrToIntDef(F[1], -1));
    Why := 'got ' + Got;
    Result := Got = F[2];
  end
  else
    Why := 'not a kind of case: ' + F[0];
end;

procedure RunCases(const CasesFile: String);
var
  Lines: TArrayOfString;
  Line, Why: String;
  I, Count, Failed: Integer;
begin
  if not LoadStringsFromFile(CasesFile, Lines) then
  begin
    Say('FAIL the cases were not read: ' + CasesFile);
    Exit;
  end;
  Count := 0;
  Failed := 0;
  for I := 0 to GetArrayLength(Lines) - 1 do
  begin
    Line := TestTrim(Lines[I]);
    if Line = '' then Continue;
    if Copy(Line, 1, 1) = '#' then Continue;
    Count := Count + 1;
    Why := '';
    if not TestCase(Line, Why) then
    begin
      Failed := Failed + 1;
      Say('FAIL line ' + IntToStr(I + 1) + ': ' + Line + ' -- ' + Why);
    end;
  end;
  if Failed = 0 then
    Say('PASS ' + IntToStr(Count) + ' cases')
  else
    Say('FAIL ' + IntToStr(Failed) + ' of ' + IntToStr(Count) + ' cases');
end;

procedure DryRun(const Mode: String);
var
  Ops: TAutoLoadOps;
  I: Integer;
begin
  if Mode = 'excel' then
  begin
    if AutoLoadExcelOpen() then Say('an Excel is running') else Say('no Excel is running');
    if FindWindowByClassName('XLMAIN') <> 0 then Say('by its window: yes') else Say('by its window: no');
    if AutoLoadProcessRuns('EXCEL.EXE') then Say('by its process: yes') else Say('by its process: no');
    // The two controls of the process's question: this program itself,
    // which is running, and a name no program has.
    if AutoLoadProcessRuns(ExtractFileName(ExpandConstant('{srcexe}'))) then
      Say('control, this program: yes')
    else
      Say('control, this program: no');
    if AutoLoadProcessRuns('no-such-program-of-frazaro.exe') then
      Say('control, a name no program has: yes')
    else
      Say('control, a name no program has: no');
    Say('PASS asked, nothing changed');
    Exit;
  end;
  SetArrayLength(Ops, 0);
  if Mode = 'uninstall' then
    AutoLoadUninstallOps(ExpandConstant('{param:path}'), ExpandConstant('{param:folder}'), ExpandConstant('{param:temp}'), Ops)
  else if Mode = 'register' then
    AutoLoadRegisterOps(ExpandConstant('{param:path}'), ExpandConstant('{param:folder}'), Ops)
  else
  begin
    Say('FAIL not a mode: ' + Mode);
    Exit;
  end;
  for I := 0 to GetArrayLength(Ops) - 1 do
    Say(AutoLoadSay(Ops[I]));
  Say('PASS ' + IntToStr(GetArrayLength(Ops)) + ' changes listed, none made');
end;

function InitializeSetup(): Boolean;
var
  Mode: String;
begin
  // Never True: this program is no installer.
  Result := False;
  SetArrayLength(Said, 0);
  try
    Mode := ExpandConstant('{param:dry}');
    if Mode = '' then
      RunCases(ExpandConstant('{param:cases}'))
    else
      DryRun(Mode);
  except
    Say('FAIL stopped: ' + GetExceptionMessage);
  end;
  SaveStringsToUTF8File(ExpandConstant('{param:out}'), Said, False);
end;
