; らーく印刷のインストーラー。scripts\build.ps1 が、できあがった exe を詰めて作る。
;
; 作るのは Inno Setup 7（使う版は scripts\ci\install-inno-setup.ps1 に書いてある）。
#if Ver < EncodeVer(7, 1, 1)
  #error Inno Setup 7.1.1 or later is required (see scripts\ci\install-inno-setup.ps1)
#endif

#define MyAppName "らーく印刷"
#define MyAppNameEn "RakuPrint"
; 版は、これから詰める exe そのものから読む（exe の版は RakuPrint.spec が app/version.py から作る）。ここに版を書かない。
; 手で書いていたころは、exe とインストーラーの版がずれたまま公開された。
#define MyAppVersion GetStringFileInfo("dist\RakuPrint\RakuPrint.exe", "ProductVersion")
#if MyAppVersion == ""
  #error dist\RakuPrint\RakuPrint.exe has no ProductVersion. Build it with PyInstaller first.
#endif
; 上書き更新とアンインストールの目印。**変えると、もう入っているアプリの上に更新できなくなる。**
; 手元で試し入れするときだけ、別の値を iscc /DMyAppId=... で渡す（scripts/smoke-test.ps1 の説明）。
#ifndef MyAppId
  #define MyAppId "{{A1B2C3D4-E5F6-7890-ABCD-EF1234567890}"
#endif
#define MyAppPublisher "Hibiki Suzuki"
#define MyAppURL "https://github.com/sukun-inu/RakuPrints"
#define MyAppExeName "RakuPrint.exe"
; アプリの中身（Python・Qt など）を入れるフォルダー。版ごとに別の名前にする（RakuPrint.spec の contents_directory と同じ）。
; 新しい版の中身を前の版の横に置き、最後に exe だけを入れ替える。だから、途中で失敗しても、前の版がそのまま動く。
#define MyAppContents "app-" + MyAppVersion
#if !DirExists("dist\RakuPrint\" + MyAppContents)
  #error dist\RakuPrint has no folder app-<version>. Check contents_directory in RakuPrint.spec.
#endif
; アプリとの申し合わせ（app/update_setup.py と同じ名前にする）。動いているあいだ、それぞれがこの目印（mutex）を立てておく。
#define AppMutexName "RakuPrintApp"
#define SetupMutexName "RakuPrintSetup"

[Setup]
AppId={#MyAppId}
AppName={#MyAppName}
AppVersion={#MyAppVersion}
AppVerName={#MyAppName} {#MyAppVersion}
AppPublisher={#MyAppPublisher}
AppPublisherURL={#MyAppURL}
AppSupportURL={#MyAppURL}
AppUpdatesURL={#MyAppURL}/releases
DefaultDirName={autopf}\{#MyAppNameEn}
DefaultGroupName={#MyAppName}
AllowNoIcons=yes
OutputDir=installer_output
OutputBaseFilename=RakuPrint_Setup_{#MyAppVersion}
SetupIconFile=icon.ico
Compression=lzma2/ultra64
SolidCompression=yes
WizardStyle=modern
ShowLanguageDialog=auto
MinVersion=10.0.17763
SetupMutex={#SetupMutexName},Global\{#SetupMutexName}
; 入れたあとにアプリを開くのは [Run] の仕事。Windows の再起動マネージャーには頼まない（二重に開く。長く待たされることもある）。
RestartApplications=no
; アプリは 64 ビットの Windows でしか動かない。32 ビットの Windows では、入れる前に、そう言って止まる。
ArchitecturesAllowed=x64compatible
; **ArchitecturesInstallIn64BitMode は付けない。** 付けると、入れる場所（Program Files (x86) → Program Files）と、
; Windows への登録の場所が変わる。もう入っている版が見つからなくなり、上書きの代わりに、2 つ目が入ってしまう。
PrivilegesRequired=lowest
PrivilegesRequiredOverridesAllowed=dialog
UninstallDisplayIcon={app}\{#MyAppExeName}
UninstallDisplayName={#MyAppName}
VersionInfoVersion={#MyAppVersion}
VersionInfoCompany={#MyAppPublisher}
VersionInfoDescription={#MyAppName} Setup
VersionInfoCopyright=Copyright © 2026 {#MyAppPublisher}
VersionInfoProductName={#MyAppName}
VersionInfoProductVersion={#MyAppVersion}

[Languages]
; アプリと同じ 4 つ。使っている Windows の言葉のものが、聞かずに選ばれる。
Name: "japanese"; MessagesFile: "compiler:Languages\Japanese.isl"
Name: "english"; MessagesFile: "compiler:Default.isl"
Name: "korean"; MessagesFile: "compiler:Languages\Korean.isl"
Name: "chinese"; MessagesFile: "compiler:Languages\ChineseSimplified.isl"

[CustomMessages]
japanese.NewerInstalled=もっと新しい版（%1）が、もう入っています。古い版（%2）に戻しますか？
english.NewerInstalled=A newer version (%1) is already installed. Do you want to go back to the older version %2?
korean.NewerInstalled=더 새로운 버전(%1)이 이미 설치되어 있습니다. 이전 버전(%2)으로 되돌리시겠습니까?
chinese.NewerInstalled=已经安装了较新的版本（%1）。要换回较旧的版本（%2）吗？

[Tasks]
Name: "desktopicon"; Description: "{cm:CreateDesktopIcon}"; GroupDescription: "{cm:AdditionalIcons}"; Flags: unchecked

[Files]
; **順番を変えない。** 先に中身を横に置き、最後に exe を入れ替える。そこで初めて、新しい版になる。
Source: "dist\RakuPrint\{#MyAppContents}\*"; DestDir: "{app}\{#MyAppContents}"; Flags: ignoreversion recursesubdirs createallsubdirs
Source: "dist\RakuPrint\{#MyAppExeName}"; DestDir: "{app}"; Flags: ignoreversion; BeforeInstall: SetOldExeAside

[Icons]
Name: "{group}\{#MyAppName}"; Filename: "{app}\{#MyAppExeName}"
Name: "{group}\{cm:UninstallProgram,{#MyAppName}}"; Filename: "{uninstallexe}"
Name: "{autodesktop}\{#MyAppName}"; Filename: "{app}\{#MyAppExeName}"; Tasks: desktopicon

[Run]
Filename: "{app}\{#MyAppExeName}"; Description: "{cm:LaunchProgram,{#StringChange(MyAppName, '&', '&&')}}"; Flags: nowait postinstall skipifsilent
; アプリの中から更新したとき。いつもの利用者の権限で開く（管理者のままでは開かない）。
Filename: "{app}\{#MyAppExeName}"; Parameters: "--after-update"; Flags: nowait runasoriginaluser; Check: IsInAppUpdate

[UninstallDelete]
; 途中で止まった更新の残り。アンインストーラーの記録に無いので、ここに書いておかないと残る（フォルダーは [Code] で消す）。
Type: files; Name: "{app}\{#MyAppExeName}.old*"
Type: files; Name: "{app}\is-*.tmp"

[Code]
var
  Started, Finished: Boolean;
  OldExe: String; // よけておいた、前の版の exe。よけていなければ空。

// アプリの中から始まった更新か（app/update_setup.py が /InAppUpdate=1 を付ける）。
function IsInAppUpdate: Boolean;
begin
  Result := ExpandConstant('{param:InAppUpdate|0}') = '1';
end;

function InstalledVersion: String;
begin
  if not RegQueryStringValue(HKA, 'Software\Microsoft\Windows\CurrentVersion\Uninstall\' +
    ExpandConstant('{#SetupSetting("AppId")}') + '_is1', 'DisplayVersion', Result) then
    Result := '';
end;

// もっと新しい版が入っていれば、聞く。何も聞かない入れ方のときは、入れずに終わる（終了コード 1）。
function InitializeSetup: Boolean;
var
  Installed, Ours: Int64;
begin
  Result := True;
  if StrToVersion(InstalledVersion, Installed) and StrToVersion('{#MyAppVersion}', Ours) then
    if ComparePackedVersion(Installed, Ours) > 0 then
    begin
      Log('A newer version is already installed: ' + InstalledVersion);
      Result := SuppressibleMsgBox(FmtMessage(CustomMessage('NewerInstalled'), [InstalledVersion, '{#MyAppVersion}']),
        mbConfirmation, MB_YESNO or MB_DEFBUTTON2, IDNO) = IDYES;
    end;
end;

// アプリは、SetupMutex を見つけると自分で終わる。それを待つ（1 分まで。Word などのプレビューを書き出している途中だと、
// アプリは窓を消したあとも、30 秒、悪いと 1 分ほど残ることがある）。
// それでも残っているもの（もう 1 つの窓など）は、このあと Windows が閉じる。印刷中で閉じられなければ、何も変えずに終わる。
function PrepareToInstall(var NeedsRestart: Boolean): String;
var
  I: Integer;
begin
  Started := True;
  for I := 1 to 120 do
    if IsInAppUpdate and CheckForMutexes('{#AppMutexName}') then
      Sleep(500)
    else
      Break;
end;

// 動いている exe は、消せないが、名前は変えられる。前の版がまだ動いていても（別の利用者の画面など）、新しい版を入れられる。
// その前の版まで動いていると、そちらによけた名前も空いていない。空いているものを探す。
procedure SetOldExeAside;
var
  Exe: String;
  I: Integer;
begin
  Exe := ExpandConstant('{app}\{#MyAppExeName}');
  I := 0;
  repeat
    I := I + 1;
    OldExe := Exe + '.old' + IntToStr(I);
  until not FileExists(OldExe) or DeleteFile(OldExe);
  if not RenameFile(Exe, OldExe) then
    OldExe := '';
end;

// 版ごとのフォルダー（app-<版>）を消す。Keep だけは残す。
// [UninstallDelete] の「app-*.*.*」では、Windows の決まりで「app-foo」も当たるので、ここで 1 つずつ確かめる。
procedure DeleteVersions(Keep: String);
var
  App: String;
  Found: TFindRec;
begin
  App := ExpandConstant('{app}\');
  if FindFirst(App + 'app-*', Found) then
    try
      repeat
        if (Found.Attributes and FILE_ATTRIBUTE_DIRECTORY <> 0) and (CompareText(Found.Name, Keep) <> 0) and
          WildcardMatch(Lowercase(Found.Name), 'app-*.*.*') then
          if not DelTree(App + Found.Name, True, True, True) then
            Log('Some files of ' + Found.Name + ' are in use. They stay until the next update.');
      until not FindNext(Found);
    finally
      FindClose(Found);
    end;
end;

// 前の版のものを消す。1 つでもまだ動いていれば、中身は全部残しておく（次の更新で消える）。
procedure RemoveOldVersions;
var
  App: String;
  Found: TFindRec;
  StillRunning: Boolean;
begin
  App := ExpandConstant('{app}\');
  StillRunning := False;
  if FindFirst(App + '{#MyAppExeName}.old*', Found) then
    try
      repeat
        if not DeleteFile(App + Found.Name) then
          StillRunning := True;
      until not FindNext(Found);
    finally
      FindClose(Found);
    end;
  if StillRunning then
    Log('An old version is still running. Its files stay until the next update.')
  else
  begin
    DeleteVersions('{#MyAppContents}');
    DelTree(App + '_internal', True, True, True); // 版ごとに分ける前の中身
  end;
end;

procedure CurStepChanged(CurStep: TSetupStep);
begin
  if CurStep = ssPostInstall then
  begin
    Finished := True;
    // 前の版があったときだけ。はじめて入れるときは、同じ名前のフォルダーがあっても、ほかのアプリのものなので触らない。
    if OldExe <> '' then
      RemoveOldVersions;
  end;
end;

// 途中で終わったとき。前の版の exe を戻す。アプリの中から始まった更新なら、前の版をもう一度開く（何が起きたかは、アプリが知らせる）。
procedure DeinitializeSetup;
var
  Exe: String;
  Code: Integer;
begin
  if Finished or not Started then
    Exit;
  Exe := ExpandConstant('{app}\{#MyAppExeName}');
  if OldExe <> '' then
  begin
    DeleteFile(Exe);
    RenameFile(OldExe, Exe);
  end;
  if IsInAppUpdate then
    ExecAsOriginalUser(Exe, '--after-update', '', SW_SHOWNORMAL, ewNoWait, Code);
end;

// アプリが動いたままアンインストールすると、使用中のファイルが残る。閉じてもらってから始める。
function InitializeUninstall: Boolean;
begin
  Result := True;
  while Result and CheckForMutexes('{#AppMutexName}') do
    Result := SuppressibleMsgBox(FmtMessage(SetupMessage(msgUninstallAppRunningError), ['{#MyAppName}']),
      mbError, MB_OKCANCEL, IDCANCEL) = IDOK;
end;

// 途中で止まった更新の残りは、アンインストーラーの記録に無い。
procedure CurUninstallStepChanged(CurUninstallStep: TUninstallStep);
begin
  if CurUninstallStep = usUninstall then
    DeleteVersions('');
end;
