// autoload.iss -- Excel's list of the add-ins it loads at its start, as
// the installer reads it and writes it (SEC.33). Included into the [Code]
// of Frazaro.iss, and into autoload_test.iss, the program that tries it.
//
// Excel keeps the list in the registry, under
// HKCU\Software\Microsoft\Office\<version>\Excel\Options: a value an
// add-in, named OPEN, OPEN1, OPEN2 and so on, read from OPEN until a name
// is missing. Excel owns those values. It writes an entry again in a form
// of its own, in quotes and sometimes behind a switch such as /R, when a
// person unticks and ticks the add-in in its Add-ins box, and it keeps the
// add-ins it knows and has not ticked under ...\Excel\Add-in Manager, a
// value named by the file's path. Until SEC.33 Frazaro found its entry by
// comparing each OPEN value with its path exactly: an entry Excel had
// written again was never found, so an upgrade wrote a second one, and an
// uninstall took the file and left the entry, and Excel then said at
// every start that it could not find the add-in. A delete from the middle
// of the list also left a name missing, where Excel stops reading.
//
// THE RULE has five parts, each a function of text alone:
//   AutoLoadTarget  the file a value names, its switches and quotes off
//   AutoLoadNames   whether a value names the add-in's file
//   AutoLoadPlan    the values after every entry of the add-in's is taken
//                   out and the entries after it are moved down
//   AutoLoadSlot    the first free place for a new entry
//   AutoLoadSlotName  the name of the value at a place
// The add-in has the same five in VBA (VLA_IDE.bas, VlaIdeAutoLoadTarget
// and its kin), for the copy of Frazaro that no installer placed. The two
// are held to one file of cases, scripts\autoload.txt: these by
// autoload_test.iss, which tools\check_autoload_twin.ps1 -Run compiles
// and runs and build_installer.ps1 requires before it builds, and the
// add-in's by TestAutoLoadRule. A change to one is a change to both.
//
// AFTER THE RULE, what touches the registry. A change is first written
// down as a list (AutoLoadUninstallOps, AutoLoadRegisterOps), which reads
// and changes nothing, and then carried out (AutoLoadRun), so that the
// test program can print what an uninstall would do on this PC and do
// none of it.
//
// Nothing here relies on the order in which "and" and "or" are tried, or
// on a library's idea of a letter, a blank or a letter's case: the VBA
// has neither, and the two must answer alike for every text.

const
  // What stands at a place in the list.
  AutoLoadAbsent = 0;   // no value of that name
  AutoLoadText = 1;     // a text, which is what an entry is
  AutoLoadOther = 2;    // a value that is not text: never written, never moved
  // The places read, OPEN and OPEN1 to OPEN50, as before SEC.33.
  AutoLoadLast = 50;
  // What one line of a list of changes does.
  AutoLoadActWrite = 1;       // a text written to a value
  AutoLoadActDelete = 2;      // a value deleted
  AutoLoadActDeleteKey = 3;   // a key deleted with everything under it
  AutoLoadActDeleteFile = 4;  // a file deleted

type
  TAutoLoadKinds = array of Integer;
  TAutoLoadOp = record
    Act: Integer;
    Key: String;    // a key under HKEY_CURRENT_USER, or a file's path
    Name: String;   // a value's name
    Text: String;   // the text written
  end;
  TAutoLoadOps = array of TAutoLoadOp;

// ---------------------------------------------------------------- the rule

// S without the blanks at its two ends. A blank is a character of code 32
// or below: the space, the tab, the ends of a line.
function AutoLoadTrim(const S: String): String;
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

// S with the letters A to Z made a to z and every other character left as
// it is: the fold of VLA_Identity.Fold in the add-in.
function AutoLoadFold(const S: String): String;
var
  I, C: Integer;
begin
  Result := S;
  for I := 1 to Length(Result) do
  begin
    C := Ord(Result[I]);
    if C >= 65 then
      if C <= 90 then
        Result[I] := Chr(C + 32);
  end;
end;

// Whether the character of code C is one of the letters A to Z or a to z.
function AutoLoadIsLetter(C: Integer): Boolean;
begin
  Result := False;
  if C >= 65 then
    if C <= 90 then
      Result := True;
  if C >= 97 then
    if C <= 122 then
      Result := True;
end;

// The file a value names. The blanks at its ends go; then each switch at
// its start, which is a slash, one letter or more, and after them a blank,
// a quote or the end; then, where a quote opens what is left, the text up
// to the quote that closes it, as it stands.
function AutoLoadTarget(const Value: String): String;
var
  S: String;
  J, K: Integer;
  Dropped: Boolean;
begin
  S := AutoLoadTrim(Value);
  repeat
    Dropped := False;
    if Copy(S, 1, 1) = '/' then
    begin
      J := 2;
      while J <= Length(S) do
      begin
        if not AutoLoadIsLetter(Ord(S[J])) then Break;
        J := J + 1;
      end;
      if J > 2 then
      begin
        if J > Length(S) then
          Dropped := True
        else if Ord(S[J]) <= 32 then
          Dropped := True
        else if S[J] = '"' then
          Dropped := True;
        if Dropped then S := AutoLoadTrim(Copy(S, J, Length(S)));
      end;
    end;
  until not Dropped;
  if Copy(S, 1, 1) = '"' then
  begin
    S := Copy(S, 2, Length(S));
    K := Pos('"', S);
    if K > 0 then S := Copy(S, 1, K - 1);
  end;
  Result := S;
end;

// Whether a value names the file at Path. A file name alone, with no
// backslash, slash or colon in it, is a file in Folder, Excel's own folder
// of add-ins, where Excel writes the name and no more. The letters A to Z
// are read without regard to case.
function AutoLoadNames(const Value, Path, Folder: String): Boolean;
var
  T, F: String;
  Bare: Boolean;
begin
  Result := False;
  T := AutoLoadTarget(Value);
  if T = '' then Exit;
  Bare := Folder <> '';
  if Pos('\', T) > 0 then Bare := False;
  if Pos('/', T) > 0 then Bare := False;
  if Pos(':', T) > 0 then Bare := False;
  if Bare then
  begin
    F := Folder;
    if Copy(F, Length(F), 1) = '\' then F := Copy(F, 1, Length(F) - 1);
    T := F + '\' + T;
  end;
  Result := AutoLoadFold(T) = AutoLoadFold(Path);
end;

// The list with the add-in's entries taken out. Kinds and Texts are the
// places from OPEN, in order, and are changed where they stand. The run
// is the entries Excel reads, from OPEN to the first name missing: the
// add-in's are taken out of it and the rest moved down, so that no name
// goes missing among them. Past the run an entry of the add-in's is taken
// out where it stands. A value that is not text is never written; with
// one in the run nothing is moved, since nothing can be moved past it.
procedure AutoLoadPlan(var Kinds: TAutoLoadKinds; var Texts: TArrayOfString; const Path, Folder: String);
var
  N, Run, I, K: Integer;
  Moves: Boolean;
begin
  N := GetArrayLength(Kinds);
  Run := 0;
  Moves := True;
  while Run < N do
  begin
    if Kinds[Run] = AutoLoadAbsent then Break;
    if Kinds[Run] = AutoLoadOther then Moves := False;
    Run := Run + 1;
  end;
  if not Moves then Run := 0;
  K := 0;
  for I := 0 to Run - 1 do
  begin
    if not AutoLoadNames(Texts[I], Path, Folder) then
    begin
      Texts[K] := Texts[I];
      K := K + 1;
    end;
  end;
  for I := K to Run - 1 do
  begin
    Kinds[I] := AutoLoadAbsent;
    Texts[I] := '';
  end;
  for I := Run to N - 1 do
  begin
    if Kinds[I] = AutoLoadText then
    begin
      if AutoLoadNames(Texts[I], Path, Folder) then
      begin
        Kinds[I] := AutoLoadAbsent;
        Texts[I] := '';
      end;
    end;
  end;
end;

// Where a new entry for the add-in goes: -1 when an entry names it
// already, whatever its form and wherever it stands; else the first place
// with no value, which is the count of the places when every one is taken.
function AutoLoadSlot(var Kinds: TAutoLoadKinds; var Texts: TArrayOfString; const Path, Folder: String): Integer;
var
  I, N: Integer;
begin
  N := GetArrayLength(Kinds);
  for I := 0 to N - 1 do
  begin
    if Kinds[I] = AutoLoadText then
    begin
      if AutoLoadNames(Texts[I], Path, Folder) then
      begin
        Result := -1;
        Exit;
      end;
    end;
  end;
  Result := N;
  for I := 0 to N - 1 do
  begin
    if Kinds[I] = AutoLoadAbsent then
    begin
      Result := I;
      Exit;
    end;
  end;
end;

// The first, unnumbered place is "OPEN"; later ones are "OPEN1", "OPEN2",
// ... -- live-verified naming, not assumed.
function AutoLoadSlotName(Index: Integer): String;
begin
  if Index = 0 then
    Result := 'OPEN'
  else
    Result := 'OPEN' + IntToStr(Index);
end;

// ------------------------------------------------- a list of changes

procedure AutoLoadAdd(var Ops: TAutoLoadOps; Act: Integer; const Key, Name, Text: String);
var
  N: Integer;
begin
  N := GetArrayLength(Ops);
  SetArrayLength(Ops, N + 1);
  Ops[N].Act := Act;
  Ops[N].Key := Key;
  Ops[N].Name := Name;
  Ops[N].Text := Text;
end;

// The changes that make the list that was into the list planned, under
// Key: a text written where the place held another, a value deleted where
// none is left. From OPEN upward, so that an entry moved down is written
// to its new place before its old one is written over or deleted: stopped
// at any line, the list holds every entry it is to keep, one of them
// perhaps twice, which Excel loads once.
procedure AutoLoadDiff(const Key: String; var WasKinds: TAutoLoadKinds; var WasTexts: TArrayOfString; var Kinds: TAutoLoadKinds; var Texts: TArrayOfString; var Ops: TAutoLoadOps);
var
  I: Integer;
  Changed: Boolean;
begin
  for I := 0 to GetArrayLength(Kinds) - 1 do
  begin
    if Kinds[I] = AutoLoadText then
    begin
      Changed := WasKinds[I] <> AutoLoadText;
      if WasTexts[I] <> Texts[I] then Changed := True;
      if Changed then AutoLoadAdd(Ops, AutoLoadActWrite, Key, AutoLoadSlotName(I), Texts[I]);
    end
    else if Kinds[I] = AutoLoadAbsent then
    begin
      if WasKinds[I] = AutoLoadText then
        AutoLoadAdd(Ops, AutoLoadActDelete, Key, AutoLoadSlotName(I), '');
    end;
  end;
end;

// ------------------------------------------------------- the registry

// Every installed Office version that has an Excel\Options key -- more
// than one can coexist (e.g. a Click-to-Run 16.0 alongside a legacy
// MSI install), so every change loops over all of them rather than
// assuming 16.0.
function AutoLoadVersions(): TArrayOfString;
var
  Names: TArrayOfString;
  Versions: TArrayOfString;
  I: Integer;
begin
  SetArrayLength(Versions, 0);
  if RegGetSubkeyNames(HKCU, 'Software\Microsoft\Office', Names) then
  begin
    for I := 0 to GetArrayLength(Names) - 1 do
    begin
      if RegKeyExists(HKCU, 'Software\Microsoft\Office\' + Names[I] + '\Excel\Options') then
      begin
        SetArrayLength(Versions, GetArrayLength(Versions) + 1);
        Versions[GetArrayLength(Versions) - 1] := Names[I];
      end;
    end;
  end;
  Result := Versions;
end;

function AutoLoadOptionsKey(const Version: String): String;
begin
  Result := 'Software\Microsoft\Office\' + Version + '\Excel\Options';
end;

// The add-ins Excel knows and has not ticked, a value named by a file's
// path.
function AutoLoadManagerKey(const Version: String): String;
begin
  Result := 'Software\Microsoft\Office\' + Version + '\Excel\Add-in Manager';
end;

// The places OPEN to OPEN50 of one Office version, as they stand.
procedure AutoLoadRead(const Version: String; var Kinds: TAutoLoadKinds; var Texts: TArrayOfString);
var
  Key, S: String;
  I: Integer;
begin
  Key := AutoLoadOptionsKey(Version);
  SetArrayLength(Kinds, AutoLoadLast + 1);
  SetArrayLength(Texts, AutoLoadLast + 1);
  for I := 0 to AutoLoadLast do
  begin
    Texts[I] := '';
    if RegQueryStringValue(HKCU, Key, AutoLoadSlotName(I), S) then
    begin
      Kinds[I] := AutoLoadText;
      Texts[I] := S;
    end
    else if RegValueExists(HKCU, Key, AutoLoadSlotName(I)) then
      Kinds[I] := AutoLoadOther
    else
      Kinds[I] := AutoLoadAbsent;
  end;
end;

// What an install does to Excel's list: the add-in's path written to the
// first free place of each Office version, and nothing where an entry
// names the file already in any form, so that an upgrade or a repair
// never writes a second.
procedure AutoLoadRegisterOps(const Path, Folder: String; var Ops: TAutoLoadOps);
var
  Versions, Texts: TArrayOfString;
  Kinds: TAutoLoadKinds;
  V, Slot: Integer;
begin
  Versions := AutoLoadVersions();
  for V := 0 to GetArrayLength(Versions) - 1 do
  begin
    AutoLoadRead(Versions[V], Kinds, Texts);
    Slot := AutoLoadSlot(Kinds, Texts, Path, Folder);
    if Slot >= 0 then
      if Slot <= AutoLoadLast then
        AutoLoadAdd(Ops, AutoLoadActWrite, AutoLoadOptionsKey(Versions[V]), AutoLoadSlotName(Slot), Path);
  end;
end;

// What an uninstall does outside the folder it installed into. In each
// Office version: the add-in's entries out of the list Excel loads, the
// later entries moved down, and its value out of the add-ins Excel knows
// and has not ticked. Then what the add-in itself kept for the person:
// the approvals given to phrasebooks, which VBA's SaveSetting keeps under
// a key of the product's name, and the script a copy that removed itself
// may have left in the temporary folder.
procedure AutoLoadUninstallOps(const Path, Folder, TempFolder: String; var Ops: TAutoLoadOps);
var
  Versions, Texts, WasTexts, Names: TArrayOfString;
  Kinds, WasKinds: TAutoLoadKinds;
  V, I: Integer;
  Key: String;
begin
  Versions := AutoLoadVersions();
  for V := 0 to GetArrayLength(Versions) - 1 do
  begin
    AutoLoadRead(Versions[V], WasKinds, WasTexts);
    AutoLoadRead(Versions[V], Kinds, Texts);
    AutoLoadPlan(Kinds, Texts, Path, Folder);
    AutoLoadDiff(AutoLoadOptionsKey(Versions[V]), WasKinds, WasTexts, Kinds, Texts, Ops);
    Key := AutoLoadManagerKey(Versions[V]);
    if RegGetValueNames(HKCU, Key, Names) then
    begin
      for I := 0 to GetArrayLength(Names) - 1 do
      begin
        if AutoLoadNames(Names[I], Path, Folder) then
          AutoLoadAdd(Ops, AutoLoadActDelete, Key, Names[I], '');
      end;
    end;
  end;
  Key := 'Software\VB and VBA Program Settings\Frazaro';
  if RegKeyExists(HKCU, Key) then
    AutoLoadAdd(Ops, AutoLoadActDeleteKey, Key, '', '');
  if TempFolder <> '' then
    if FileExists(TempFolder + '\VlaSelfDelete.ps1') then
      AutoLoadAdd(Ops, AutoLoadActDeleteFile, TempFolder + '\VlaSelfDelete.ps1', '', '');
end;

// One change as a line of words, for the test program.
function AutoLoadSay(var Op: TAutoLoadOp): String;
begin
  if Op.Act = AutoLoadActWrite then
    Result := 'write the value ' + Op.Name + ' = ' + Op.Text + ' under HKCU\' + Op.Key
  else if Op.Act = AutoLoadActDelete then
    Result := 'delete the value ' + Op.Name + ' under HKCU\' + Op.Key
  else if Op.Act = AutoLoadActDeleteKey then
    Result := 'delete the key HKCU\' + Op.Key
  else if Op.Act = AutoLoadActDeleteFile then
    Result := 'delete the file ' + Op.Key
  else
    Result := 'nothing';
end;

// The changes carried out, in their order. A text holding a percent sign
// is written as the kind of text Windows expands, which it may have been:
// the kind is not readable here, and a text of the plain kind holding one
// reads the same either way. A text without one keeps the kind of the
// value it is written over.
procedure AutoLoadRun(var Ops: TAutoLoadOps);
var
  I: Integer;
begin
  for I := 0 to GetArrayLength(Ops) - 1 do
  begin
    if Ops[I].Act = AutoLoadActWrite then
    begin
      if Pos('%', Ops[I].Text) > 0 then
        RegWriteExpandStringValue(HKCU, Ops[I].Key, Ops[I].Name, Ops[I].Text)
      else
        RegWriteStringValue(HKCU, Ops[I].Key, Ops[I].Name, Ops[I].Text);
    end
    else if Ops[I].Act = AutoLoadActDelete then
      RegDeleteValue(HKCU, Ops[I].Key, Ops[I].Name)
    else if Ops[I].Act = AutoLoadActDeleteKey then
      RegDeleteKeyIncludingSubkeys(HKCU, Ops[I].Key)
    else if Ops[I].Act = AutoLoadActDeleteFile then
      DeleteFile(Ops[I].Key);
  end;
end;

// --------------------------------------------------------- Excel open

function AutoLoadOwnProcess(): Cardinal;
external 'GetCurrentProcessId@kernel32.dll stdcall';

// Whether a program of that file name is running in this Windows session,
// asked of Windows' own list of processes on this PC (WMI, which goes to
// no network). Another person's session is not counted: their Excel
// cannot hold this person's add-in, and this person cannot close it.
// False where Windows will not say.
function AutoLoadProcessRuns(const ExeName: String): Boolean;
var
  Locator, Services, Found: Variant;
  Session: Integer;
begin
  Result := False;
  try
    Locator := CreateOleObject('WbemScripting.SWbemLocator');
    Services := Locator.ConnectServer('.', 'root\CIMV2');
    Found := Services.ExecQuery('SELECT SessionId FROM Win32_Process WHERE ProcessId = ' + IntToStr(AutoLoadOwnProcess()));
    if Found.Count < 1 then Exit;
    Session := Found.ItemIndex(0).SessionId;
    Found := Services.ExecQuery('SELECT ProcessId FROM Win32_Process WHERE Name = ''' + ExeName + ''' AND SessionId = ' + IntToStr(Session));
    Result := Found.Count > 0;
  except
  end;
end;

// Whether an Excel is running: by its main window, which a hidden Excel
// has too, and then by its process, which outlives the window by the
// moment Excel takes to close. Excel writes its list of add-ins as it
// closes, so an entry taken out while it runs can come back, pointing at
// a file that is gone.
function AutoLoadExcelOpen(): Boolean;
begin
  Result := FindWindowByClassName('XLMAIN') <> 0;
  if not Result then Result := AutoLoadProcessRuns('EXCEL.EXE');
end;

// True once no Excel is running; False when the person chose Cancel, or
// when the messages are suppressed and Excel is open, since no one is
// there to close it.
function AutoLoadExcelClosed(): Boolean;
begin
  Result := True;
  while AutoLoadExcelOpen() do
  begin
    if SuppressibleMsgBox('Frazaro can be removed only while Excel is closed.' + #13#10 + #13#10 +
        'Close Excel, then choose Retry. Cancel leaves Frazaro installed.' + #13#10 + #13#10 +
        'If no Excel window is open, Excel is still running out of sight: end it in Task Manager, or sign out of Windows and in again.',
        mbInformation, MB_RETRYCANCEL, IDCANCEL) <> IDRETRY then
    begin
      Result := False;
      Exit;
    end;
  end;
end;
