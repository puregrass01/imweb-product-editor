; 아임웹 상품수정기 - Inno Setup 설치파일 스크립트
; 직접 실행하지 말고 build.ps1(설치파일_다시만들기.bat)로 빌드하세요.
; build.ps1이 DistDir / AppDir / HereDir / OutDir / AppVersion 값을 넘겨줍니다.

#define AppName "아임웹 상품수정기"
#define AppExe "ImwebProductEditor.exe"
; 작업 폴더: 문서\아임웹상품수정기  (내 데이터: API 키·백업·저장본·매칭표·작업 내역. imweb_paths.py의 DATA_DIR과 같아야 함)
#define WorkDir "{userdocs}\아임웹상품수정기"

[Setup]
AppId={{6E1C0B7A-4D52-4F3B-9C8E-2A7D5B913F40}
AppName={#AppName}
AppVersion={#AppVersion}
AppPublisher=퓨어그래스
DefaultDirName={localappdata}\Programs\ImwebProductEditor
DisableProgramGroupPage=yes
PrivilegesRequired=lowest
OutputDir={#OutDir}
OutputBaseFilename=아임웹상품수정기_설치
Compression=lzma2
SolidCompression=yes
WizardStyle=modern
UninstallDisplayIcon={app}\{#AppExe}
UninstallDisplayName={#AppName}
CloseApplications=yes
; 프로그램(exe)이 64비트이므로 64비트 Windows 전용
ArchitecturesAllowed=x64compatible
ArchitecturesInstallIn64BitMode=x64compatible

[Languages]
Name: "korean"; MessagesFile: "compiler:Languages\Korean.isl"

[Tasks]
Name: "desktopicon"; Description: "바탕화면에 바로가기 만들기"; GroupDescription: "추가 작업:"

[Files]
; 프로그램 본체 (업데이트 시 항상 덮어씀)
Source: "{#DistDir}\*"; DestDir: "{app}"; Flags: ignoreversion recursesubdirs createallsubdirs

; 시작 안내 (작업 폴더에 두어 쉽게 열어볼 수 있게 함, 업데이트 시 최신으로 덮어씀)
Source: "{#HereDir}\시작하기.txt"; DestDir: "{#WorkDir}"; Flags: ignoreversion

; 연습용 이미지 (처음 설치할 때만 복사, 지워도 다시 만들지 않음, 제거해도 남김)
Source: "{#AppDir}\@프로그램 데이터(백업·캐시·사용방법)\manual\연습용_이미지\*"; DestDir: "{#WorkDir}\manual\연습용_이미지"; Flags: onlyifdoesntexist uninsneveruninstall skipifsourcedoesntexist recursesubdirs

; 썸네일 기준 엑셀 (처음 설치할 때만 복사 — 그 PC에서 고친 기준 엑셀은 덮어쓰지 않음, 제거해도 남김)
Source: "{#AppDir}\썸네일 매칭\상품 썸네일 매칭.xlsx"; DestDir: "{#WorkDir}\썸네일 매칭"; Flags: onlyifdoesntexist uninsneveruninstall skipifsourcedoesntexist

[Icons]
Name: "{userprograms}\{#AppName}"; Filename: "{app}\{#AppExe}"; WorkingDir: "{#WorkDir}"
Name: "{userprograms}\{#AppName} 작업폴더"; Filename: "{#WorkDir}"
Name: "{userdesktop}\{#AppName}"; Filename: "{app}\{#AppExe}"; WorkingDir: "{#WorkDir}"; Tasks: desktopicon

[Run]
Filename: "{app}\{#AppExe}"; Description: "지금 실행하기"; WorkingDir: "{#WorkDir}"; Flags: nowait postinstall skipifsilent
