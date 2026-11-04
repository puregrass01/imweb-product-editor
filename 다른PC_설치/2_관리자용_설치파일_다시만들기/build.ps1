# 아임웹 상품수정기 - 다른 PC용 설치파일(setup exe) 빌드
# 1) PyInstaller로 Python 없이 실행되는 exe 생성
# 2) Inno Setup으로 설치파일 생성 -> 다른PC_설치\1_설치파일_다른PC에서_실행\아임웹상품수정기_설치.exe
$ErrorActionPreference = "Stop"

$here   = $PSScriptRoot                                   # 다른PC_설치\2_관리자용_설치파일_다시만들기
$appDir = Split-Path (Split-Path $here -Parent) -Parent   # 06. 아임웹 수정 (프로그램 폴더)
$outDir = Join-Path (Split-Path $here -Parent) "1_설치파일_다른PC에서_실행"
# 빌드 중간 파일은 OneDrive 밖 임시 폴더에서 처리
$work   = Join-Path $env:TEMP "ImwebProductEditor_build"

# Python 찾기 (py 런처 우선)
$py = $null
foreach ($c in @("py", "python")) {
    $cmd = Get-Command $c -ErrorAction SilentlyContinue
    if ($cmd) { $py = $cmd.Source; break }
}
if (-not $py) { throw "Python을 찾을 수 없습니다." }

# Inno Setup 컴파일러 찾기
$iscc = @(
    "$env:LOCALAPPDATA\Programs\Inno Setup 6\ISCC.exe",
    "${env:ProgramFiles(x86)}\Inno Setup 6\ISCC.exe",
    "$env:ProgramFiles\Inno Setup 6\ISCC.exe"
) | Where-Object { Test-Path $_ } | Select-Object -First 1
if (-not $iscc) { throw "Inno Setup 6이 없습니다. 'winget install JRSoftware.InnoSetup' 으로 설치하세요." }

Write-Host "[1/4] 필요한 Python 패키지 확인..."
& $py -m pip install --quiet --disable-pip-version-check pyinstaller tkinterweb pillow
if ($LASTEXITCODE -ne 0) { throw "pip install 실패" }

Write-Host "[2/4] 사용방법 파일 정리..."
if (Test-Path $work) { Remove-Item $work -Recurse -Force }
$stage = Join-Path $work "stage\manual"
New-Item -ItemType Directory -Force $stage | Out-Null
$manualDir = Join-Path $appDir "@프로그램 데이터(백업·캐시·사용방법)\manual"
Copy-Item "$manualDir\*.html" $stage
Copy-Item "$manualDir\img" (Join-Path $stage "img") -Recurse
if (-not (Test-Path "$stage\start.html")) { throw "manual 폴더에 사용방법(start.html)이 없습니다. manual\매뉴얼_만들기.py를 먼저 실행하세요." }

Write-Host "[3/4] PyInstaller로 exe 빌드..."
& $py -m PyInstaller --noconfirm --clean --windowed `
    --name ImwebProductEditor `
    --collect-all tkinterweb --collect-all tkinterweb_tkhtml `
    --add-data "$stage;manual" `
    --distpath "$work\dist" --workpath "$work\build" --specpath $work `
    "$appDir\@코드\imweb_gui.py"
if ($LASTEXITCODE -ne 0) { throw "PyInstaller 빌드 실패" }

Write-Host "[4/4] Inno Setup으로 설치파일 생성..."
$version = Get-Date -Format "yyyy.MM.dd.HHmm"
New-Item -ItemType Directory -Force $outDir | Out-Null
& $iscc /Q "/DDistDir=$work\dist\ImwebProductEditor" "/DAppDir=$appDir" "/DHereDir=$here" "/DOutDir=$outDir" "/DAppVersion=$version" "$here\installer.iss"
if ($LASTEXITCODE -ne 0) { throw "Inno Setup 빌드 실패" }

Write-Host ""
Write-Host "완료: $outDir\아임웹상품수정기_설치.exe (버전 $version)"
