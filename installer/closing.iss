// closing.iss -- the uninstaller's closing line (SEC.33): what of a
// person's own it left in Frazaro's folder, said once as it ends. Included
// into the [Code] of Frazaro.iss.
//
// Since the narrower delete an uninstall removes what Setup installed and
// what the add-in wrote, each file by its name, and a folder only when
// nothing is left in it. A phrasebook a person put beside the add-in
// therefore stays, and the folder with it. Setup's own last words are the
// same either way ("Frazaro was successfully removed from your
// computer."), so a person was told nothing of a folder still standing
// with their files in it. The line here says it: the folder, how many
// files, the first of them by name, and that the folder is theirs to
// delete. Where nothing of a person's own is left it says nothing.
//
// It reads names and says them. It changes nothing: no file or folder is
// written, deleted, moved or run from here, and nothing of the registry is
// read (tools\check_autoload_twin.ps1 holds that).
//
// WHAT IS A PERSON'S OWN is every file under the folder that is not one of
// Frazaro's: the files Setup installs ([Files] of Frazaro.iss), the two it
// deletes by name ([UninstallDelete]) and the uninstaller's own three. One
// of those still standing is a file the uninstall could not remove, which
// Setup's last words say for themselves ("Some elements could not be
// removed."); to call it the person's would be false. Their names are
// written out below, in ClosingOwnInApp and ClosingOwnInProfile, and the
// check holds every name of those two sections to stand there, so a file
// Setup begins to install cannot be told to a person as their own.
//
// TWO FOLDERS, which are one on every PC where Setup chose the folder: the
// folder Setup installed into, {app}, and the person's folder of Frazaro's,
// {userappdata}\Frazaro, where the add-in keeps its history wherever it
// was installed. Setup /DIR= parts them, and then each is looked in. The
// advice to delete the folder is given for the second alone, a folder that
// is there for Frazaro and nothing else: a folder named with /DIR= may be
// one of the person's own, with everything else they keep in it.

const
  // The names said for a folder; the files after them are counted.
  ClosingShown = 8;
  // The files and folders looked at under a folder before the look is cut
  // short and the count given as "at least": a folder of a person's own,
  // which Setup /DIR= can name, may hold a disk's worth.
  ClosingLooked = 5000;
  // Windows' marks of a folder and of a link to another place
  // (FILE_ATTRIBUTE_DIRECTORY, FILE_ATTRIBUTE_REPARSE_POINT).
  ClosingIsFolder = $10;
  ClosingIsLink = $400;

// True when Path names something under Folder; Rest is then its name from
// there. Names are compared without their letters' case, as Windows
// compares the names of files.
function ClosingUnder(const Path, Folder: String; var Rest: String): Boolean;
var
  Head: String;
begin
  Result := False;
  Rest := '';
  Head := AddBackslash(Folder);
  if Length(Path) <= Length(Head) then Exit;
  if CompareText(Copy(Path, 1, Length(Head)), Head) <> 0 then Exit;
  Rest := Copy(Path, Length(Head) + 1, Length(Path));
  Result := True;
end;

// The uninstaller's own files as Setup names them: unins000.exe, its
// record unins000.dat and its messages unins000.msg, the three digits any.
function ClosingIsUninstaller(const Name: String): Boolean;
var
  Lower, Ext: String;
  I: Integer;
begin
  Result := False;
  Lower := Lowercase(Name);
  if Length(Lower) <> 12 then Exit;
  if Copy(Lower, 1, 5) <> 'unins' then Exit;
  for I := 6 to 8 do
  begin
    if Ord(Lower[I]) < 48 then Exit;
    if Ord(Lower[I]) > 57 then Exit;
  end;
  Ext := Copy(Lower, 9, 4);
  if Ext = '.exe' then Result := True;
  if Ext = '.dat' then Result := True;
  if Ext = '.msg' then Result := True;
end;

// Frazaro's own files in the folder Setup installed into, each by its name
// from that folder: what [Files] installs there, the lock file Excel
// leaves beside the add-in, which [UninstallDelete] names, and the
// uninstaller's three.
function ClosingOwnInApp(const Name: String): Boolean;
var
  Lower: String;
begin
  Lower := Lowercase(Name);
  Result := ClosingIsUninstaller(Name);
  if Lower = 'frazaro.xlam' then Result := True;
  if Lower = '~$frazaro.xlam' then Result := True;
  if Lower = 'scripts\prelude.vla' then Result := True;
  if Lower = 'scripts\english.vla' then Result := True;
end;

// Frazaro's own file in the person's folder of Frazaro's: the console's
// history, which the add-in writes there and [UninstallDelete] names.
function ClosingOwnInProfile(const Name: String): Boolean;
begin
  Result := Lowercase(Name) = 'history.txt';
end;

// Whether the file at Path is one of Frazaro's own. App is the folder
// Setup installed into and Profile the person's folder of Frazaro's.
function ClosingOwn(const Path, App, Profile: String): Boolean;
var
  Rest: String;
begin
  Result := False;
  if ClosingUnder(Path, App, Rest) then
    if ClosingOwnInApp(Rest) then Result := True;
  if ClosingUnder(Path, Profile, Rest) then
    if ClosingOwnInProfile(Rest) then Result := True;
end;

// The files under Root that are not Frazaro's: Count of them, and into
// Names the first, each by its name from Root. Under is the folder looked
// in now, by its name from Root, empty for Root itself. A folder's own
// files come before the files of the folders in it. A link to a folder is
// not followed, since what it leads to is in another place. Looked counts
// every file and folder looked at, and the look ends where it reaches
// ClosingLooked.
procedure ClosingLook(const Root, Under, App, Profile: String; var Names: TArrayOfString; var Count, Looked: Integer);
var
  Rec: TFindRec;
  Folders: TArrayOfString;
  Here, Name: String;
  I, N: Integer;
begin
  if Under = '' then Here := Root else Here := AddBackslash(Root) + Under;
  SetArrayLength(Folders, 0);
  if FindFirst(AddBackslash(Here) + '*', Rec) then
  begin
    try
      repeat
        if Rec.Name <> '.' then
          if Rec.Name <> '..' then
          begin
            Looked := Looked + 1;
            if Under = '' then Name := Rec.Name else Name := Under + '\' + Rec.Name;
            if (Rec.Attributes and ClosingIsFolder) <> 0 then
            begin
              if (Rec.Attributes and ClosingIsLink) = 0 then
              begin
                N := GetArrayLength(Folders);
                SetArrayLength(Folders, N + 1);
                Folders[N] := Name;
              end;
            end
            else if not ClosingOwn(AddBackslash(Root) + Name, App, Profile) then
            begin
              Count := Count + 1;
              N := GetArrayLength(Names);
              if N < ClosingShown then
              begin
                SetArrayLength(Names, N + 1);
                Names[N] := Name;
              end;
            end;
          end;
      until (Looked >= ClosingLooked) or (not FindNext(Rec));
    finally
      FindClose(Rec);
    end;
  end;
  for I := 0 to GetArrayLength(Folders) - 1 do
    if Looked < ClosingLooked then
      ClosingLook(Root, Folders[I], App, Profile, Names, Count, Looked);
end;

// "1 file" or "3 files".
function ClosingMany(Count: Integer): String;
begin
  if Count = 1 then Result := '1 file' else Result := IntToStr(Count) + ' files';
end;

// One folder's part of the line: how many, the folder, the names. AtLeast
// when the look was cut short, so that the count is a floor and is said
// as one.
function ClosingPart(const Folder: String; var Names: TArrayOfString; Count: Integer; AtLeast: Boolean): String;
var
  I, Shown: Integer;
  Least: String;
begin
  if AtLeast then Least := 'at least ' else Least := '';
  Shown := GetArrayLength(Names);
  Result := 'This folder still holds ' + Least + ClosingMany(Count) + ' that Frazaro did not install:' + #13#10 +
            Folder + #13#10 + #13#10;
  for I := 0 to Shown - 1 do
    Result := Result + '    ' + Names[I] + #13#10;
  if Count > Shown then
    Result := Result + '    and ' + Least + IntToStr(Count - Shown) + ' more' + #13#10;
end;

// The closing line, or the empty text where nothing of a person's own is
// left. Where the two folders are one, or one holds the other, the outer
// one is looked in and no file is said twice.
function ClosingText(const App, Profile: String): String;
var
  Roots, Names: TArrayOfString;
  A, P, Rest, Parts: String;
  I, Count, Looked, Total, Listed: Integer;
  ProfileAlone: Boolean;
begin
  Result := '';
  A := RemoveBackslashUnlessRoot(App);
  P := RemoveBackslashUnlessRoot(Profile);
  if CompareText(A, P) = 0 then
  begin
    SetArrayLength(Roots, 1);
    Roots[0] := P;
  end
  else if ClosingUnder(A, P, Rest) then
  begin
    SetArrayLength(Roots, 1);
    Roots[0] := P;
  end
  else if ClosingUnder(P, A, Rest) then
  begin
    SetArrayLength(Roots, 1);
    Roots[0] := A;
  end
  else
  begin
    SetArrayLength(Roots, 2);
    Roots[0] := A;
    Roots[1] := P;
  end;
  Parts := '';
  Total := 0;
  Listed := 0;
  ProfileAlone := True;
  for I := 0 to GetArrayLength(Roots) - 1 do
  begin
    SetArrayLength(Names, 0);
    Count := 0;
    Looked := 0;
    if DirExists(Roots[I]) then
      ClosingLook(Roots[I], '', A, P, Names, Count, Looked);
    if Count > 0 then
    begin
      if Parts <> '' then Parts := Parts + #13#10;
      Parts := Parts + ClosingPart(Roots[I], Names, Count, Looked >= ClosingLooked);
      Total := Total + Count;
      Listed := Listed + 1;
      if CompareText(Roots[I], P) <> 0 then ProfileAlone := False;
    end;
  end;
  if Listed = 0 then Exit;
  if Total = 1 then
    Result := 'Frazaro left your own file where it was.'
  else
    Result := 'Frazaro left your own files where they were.';
  Result := Result + #13#10 + #13#10 + Parts;
  if Listed <> 1 then ProfileAlone := False;
  if ProfileAlone then
  begin
    if Total = 1 then
      Result := Result + #13#10 + 'Delete the folder yourself when you no longer need it.'
    else
      Result := Result + #13#10 + 'Delete the folder yourself when you no longer need them.';
  end
  else
    Result := Copy(Result, 1, Length(Result) - 2);
end;

// The line said, once, as the uninstall ends: Frazaro.iss calls this at
// usDone, which Setup reaches after its own last words. A silent
// uninstall is shown no box, as Setup shows it none of its own; the line
// goes into its log all the same, where a log was asked for. The
// uninstall has finished by now, so nothing here may make it look as if
// it had failed: whatever goes wrong is written to the log and no more.
procedure ClosingSay(const App, Profile: String);
var
  Text, Rest: String;
  P: Integer;
begin
  try
    Text := ClosingText(App, Profile);
    if Text = '' then
      Log('No closing line: nothing of a person''s own is left.')
    else
    begin
      Rest := Text;
      repeat
        P := Pos(#13#10, Rest);
        if P > 0 then
        begin
          Log('Closing line| ' + Copy(Rest, 1, P - 1));
          Rest := Copy(Rest, P + 2, Length(Rest));
        end
        else
          Log('Closing line| ' + Rest);
      until P = 0;
      if not UninstallSilent() then
        MsgBox(Text, mbInformation, MB_OK);
    end;
  except
    Log('The closing line was not said: ' + GetExceptionMessage);
  end;
end;
