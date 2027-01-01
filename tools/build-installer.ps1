# Build bản phát hành và đóng gói bộ cài vào artifacts\installer.
$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot
$art = if ($env:ArtifactsPath) { $env:ArtifactsPath } else { Join-Path $root 'artifacts' }
dotnet build (Join-Path $root 'src\ChuanHoa.AddIn') -c Release -nologo -v q
if ($LASTEXITCODE -ne 0) { throw 'Build lỗi' }
$iscc = "${env:ProgramFiles(x86)}\Inno Setup 6\ISCC.exe"
if (-not (Test-Path $iscc)) { throw 'Cần cài Inno Setup 6' }
& $iscc /Q "/DBinDir=$art\bin\ChuanHoa.AddIn\release" "/DOutDir=$art\installer" (Join-Path $root 'installer\setup.iss')
if ($LASTEXITCODE -ne 0) { throw 'Đóng gói lỗi' }
Get-ChildItem "$art\installer" | Select-Object FullName, Length | Format-List
