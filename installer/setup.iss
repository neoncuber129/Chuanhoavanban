; Cài theo từng người dùng, không cần quyền quản trị. Đăng ký cho cả Word 32-bit và 64-bit.
#ifndef BinDir
  #define BinDir "..\artifacts\bin\ChuanHoa.AddIn\release"
#endif
#ifndef OutDir
  #define OutDir "..\artifacts\installer"
#endif
#define AppVer GetFileVersion(BinDir + "\ChuanHoa.AddIn.dll")
#define Asm "ChuanHoa.AddIn, Version=1.0.0.0, Culture=neutral, PublicKeyToken=null"
#define Connect "{{6E0B6B0A-6C0E-4B7C-9C55-2C1C6B5B8F31}"
#define Pane "{{A2B4B9E2-0B0D-4C38-8E0F-7E0B7C3B2A44}"

[Setup]
AppId={{5B7B0A0E-6F0B-4B0B-9A55-CF1B7A0D3E10}
AppName=Chuẩn hoá văn bản cho Word
AppVersion={#AppVer}
AppPublisher=ChuanHoaVanBan
DefaultDirName={localappdata}\Programs\ChuanHoaVanBan
DisableDirPage=yes
DisableProgramGroupPage=yes
PrivilegesRequired=lowest
ArchitecturesInstallIn64BitMode=x64compatible
OutputDir={#OutDir}
OutputBaseFilename=ChuanHoaVanBan-Setup
Compression=lzma2
SolidCompression=yes
WizardStyle=modern
; Word giữ tệp DLL khi đang mở. Kiểm tra ở phần [Code] thay vì tự đóng Word của người dùng.
CloseApplications=no
UninstallDisplayName=Chuẩn hoá văn bản cho Word

[Languages]
Name: "vi"; MessagesFile: "compiler:Default.isl"

[Messages]
vi.WelcomeLabel1=Cài đặt Chuẩn hoá văn bản cho Word
vi.ButtonInstall=&Cài đặt
vi.ButtonNext=&Tiếp tục
vi.ButtonBack=&Quay lại
vi.ButtonCancel=Huỷ
vi.ButtonFinish=&Hoàn tất
vi.WizardReady=Sẵn sàng cài đặt
vi.ReadyLabel1=Chương trình sẽ được cài cho riêng tài khoản này, không cần quyền quản trị.
vi.ReadyLabel2b=Bấm Cài đặt để tiếp tục.
vi.WizardInstalling=Đang cài đặt
vi.InstallingLabel=Vui lòng chờ trong giây lát.
vi.FinishedHeadingLabel=Đã cài đặt xong
vi.FinishedLabelNoIcons=Mở Word, thẻ "Chuẩn hoá VB" nằm cạnh thẻ Home.
vi.FinishedLabel=Mở Word, thẻ "Chuẩn hoá VB" nằm cạnh thẻ Home.
vi.ClickFinish=Bấm Hoàn tất để thoát.

[Files]
Source: "{#BinDir}\ChuanHoa.AddIn.dll"; DestDir: "{app}"; Flags: ignoreversion
Source: "{#BinDir}\ChuanHoa.Core.dll"; DestDir: "{app}"; Flags: ignoreversion

[Registry]
#define Reg(Root, Id, ProgId, Cls, Check) \
  "Root: " + Root + "; Subkey: ""Software\Classes\" + ProgId + """; ValueType: string; ValueData: """ + Cls + """; Flags: uninsdeletekey" + Check + NewLine + \
  "Root: " + Root + "; Subkey: ""Software\Classes\" + ProgId + "\CLSID""; ValueType: string; ValueData: """ + Id + """" + Check + NewLine + \
  "Root: " + Root + "; Subkey: ""Software\Classes\CLSID\" + Id + """; ValueType: string; ValueData: """ + Cls + """; Flags: uninsdeletekey" + Check + NewLine + \
  "Root: " + Root + "; Subkey: ""Software\Classes\CLSID\" + Id + "\ProgId""; ValueType: string; ValueData: """ + ProgId + """" + Check + NewLine + \
  "Root: " + Root + "; Subkey: ""Software\Classes\CLSID\" + Id + "\InprocServer32""; ValueType: string; ValueData: ""mscoree.dll""" + Check + NewLine + \
  "Root: " + Root + "; Subkey: ""Software\Classes\CLSID\" + Id + "\InprocServer32""; ValueType: string; ValueName: ""ThreadingModel""; ValueData: ""Both""" + Check + NewLine + \
  "Root: " + Root + "; Subkey: ""Software\Classes\CLSID\" + Id + "\InprocServer32""; ValueType: string; ValueName: ""Class""; ValueData: """ + Cls + """" + Check + NewLine + \
  "Root: " + Root + "; Subkey: ""Software\Classes\CLSID\" + Id + "\InprocServer32""; ValueType: string; ValueName: ""Assembly""; ValueData: """ + Asm + """" + Check + NewLine + \
  "Root: " + Root + "; Subkey: ""Software\Classes\CLSID\" + Id + "\InprocServer32""; ValueType: string; ValueName: ""RuntimeVersion""; ValueData: ""v4.0.30319""" + Check + NewLine + \
  "Root: " + Root + "; Subkey: ""Software\Classes\CLSID\" + Id + "\InprocServer32""; ValueType: string; ValueName: ""CodeBase""; ValueData: ""file:///{code:AppUrl}/ChuanHoa.AddIn.dll""" + Check + NewLine

#emit Reg("HKCU32", Connect, "ChuanHoaVanBan.Connect", "ChuanHoa.AddIn.Connect", "")
#emit Reg("HKCU32", Pane, "ChuanHoaVanBan.IssuePane", "ChuanHoa.AddIn.UI.IssuePane", "")
#emit Reg("HKCU64", Connect, "ChuanHoaVanBan.Connect", "ChuanHoa.AddIn.Connect", "; Check: IsWin64")
#emit Reg("HKCU64", Pane, "ChuanHoaVanBan.IssuePane", "ChuanHoa.AddIn.UI.IssuePane", "; Check: IsWin64")

; Máy tắt UAC: Word chạy quyền cao và .NET khi đó bỏ qua lớp COM đăng ký theo người dùng, nên phải đăng ký ở mức máy.
#emit Reg("HKLM32", Connect, "ChuanHoaVanBan.Connect", "ChuanHoa.AddIn.Connect", "; Check: NeedMachine")
#emit Reg("HKLM32", Pane, "ChuanHoaVanBan.IssuePane", "ChuanHoa.AddIn.UI.IssuePane", "; Check: NeedMachine")
#emit Reg("HKLM64", Connect, "ChuanHoaVanBan.Connect", "ChuanHoa.AddIn.Connect", "; Check: IsWin64 and NeedMachine")
#emit Reg("HKLM64", Pane, "ChuanHoaVanBan.IssuePane", "ChuanHoa.AddIn.UI.IssuePane", "; Check: IsWin64 and NeedMachine")

Root: HKCU; Subkey: "Software\Microsoft\Office\Word\Addins\ChuanHoaVanBan.Connect"; ValueType: string; ValueName: "FriendlyName"; ValueData: "Chuẩn hoá văn bản"; Flags: uninsdeletekey
Root: HKCU; Subkey: "Software\Microsoft\Office\Word\Addins\ChuanHoaVanBan.Connect"; ValueType: string; ValueName: "Description"; ValueData: "Chuẩn hoá thể thức văn bản theo Nghị định 30/2020/NĐ-CP và Hướng dẫn 05-HD/VPTW"
Root: HKCU; Subkey: "Software\Microsoft\Office\Word\Addins\ChuanHoaVanBan.Connect"; ValueType: dword; ValueName: "LoadBehavior"; ValueData: 3

[Code]
function AppUrl(Param: String): String;
begin
  Result := ExpandConstant('{app}');
  StringChangeEx(Result, '\', '/', True);
  { Dấu cách và dấu # trong tên tài khoản phải mã hoá khi viết thành địa chỉ file:/// }
  StringChangeEx(Result, '%', '%25', True);
  StringChangeEx(Result, ' ', '%20', True);
  StringChangeEx(Result, '#', '%23', True);
end;

{ Chỉ đúng khi UAC tắt và tài khoản có quyền quản trị; tài khoản thường vẫn dùng được đăng ký theo người dùng. }
function NeedMachine(): Boolean;
var
  Lua: Cardinal;
begin
  Result := IsAdmin and RegQueryDWordValue(HKLM, 'SOFTWARE\Microsoft\Windows\CurrentVersion\Policies\System', 'EnableLUA', Lua) and (Lua = 0);
end;

function WordRunning(): Boolean;
begin
  Result := FindWindowByClassName('OpusApp') <> 0;
end;

function AskCloseWord(): Boolean;
begin
  Result := True;
  while WordRunning() do
    if SuppressibleMsgBox('Word đang mở. Hãy lưu văn bản, đóng Word rồi bấm Thử lại.', mbInformation, MB_RETRYCANCEL, IDCANCEL) = IDCANCEL then
    begin
      Result := False;
      Exit;
    end;
end;

function InitializeSetup(): Boolean;
begin
  Result := AskCloseWord();
  if Result and not IsDotNetInstalled(net48, 0) then
  begin
    SuppressibleMsgBox('Máy này cần .NET Framework 4.8. Windows 10 (1903 trở lên) và Windows 11 đã có sẵn; máy cũ hơn hãy cài qua Windows Update.', mbError, MB_OK, IDOK);
    Result := False;
  end;
end;

function InitializeUninstall(): Boolean;
begin
  Result := AskCloseWord();
end;
