param([string]$DistributionRoot, [switch]$Lite)

$ErrorActionPreference = 'Stop'
$env:DISABLE_MODEL_SOURCE_CHECK = 'True'
$env:PADDLE_PDX_DISABLE_MODEL_SOURCE_CHECK = 'True'
$env:HF_HUB_OFFLINE = '1'
$project = Split-Path -Parent $MyInvocation.MyCommand.Path
$python = Join-Path $project '.venv\Scripts\python.exe'
if (-not (Test-Path -LiteralPath $python)) { throw "Project-local runtime not found: $python" }
$manifest = Join-Path $project 'models\manifest.json'
# 精简版不打包 OCR 模型，因此不要求本地已准备模型
if (-not $Lite -and -not (Test-Path -LiteralPath $manifest)) { throw 'Local model manifest missing; run setup.ps1 using domestic sources.' }
$templates = Join-Path $project 'templates'
if (-not (Test-Path -LiteralPath $templates)) { throw 'Editable receipt templates missing.' }
$buildInfo = Join-Path $project 'build-info.json'
$chinaTime = [System.TimeZoneInfo]::ConvertTime([DateTimeOffset]::Now, [System.TimeZoneInfo]::FindSystemTimeZoneById('China Standard Time'))
$edition = if ($Lite) { 'lite' } else { 'full' }
$buildMetadata = @{ built_at = $chinaTime.ToString('yyyy-MM-ddTHH:mm:sszzz'); edition = $edition } | ConvertTo-Json
Set-Content -LiteralPath $buildInfo -Value $buildMetadata -Encoding utf8
$DistributionRoot = if ($DistributionRoot) {
    [System.IO.Path]::GetFullPath($DistributionRoot, $project)
} else {
    Join-Path (Join-Path $project 'dist') '资料转Excel正式版1.0'
}
$out = Join-Path $DistributionRoot '资料转Excel离线版'
if (Test-Path -LiteralPath $out) { throw "Output directory already exists; choose a new DistributionRoot: $out" }
$pyInstallerArgs = @(
    '-m','PyInstaller','--noconfirm','--clean','--windowed','--onedir',
    '--name','资料转Excel离线版','--distpath',$DistributionRoot,
    '--workpath',(Join-Path $project 'build')
)
if ($Lite) {
    # 精简版：不带 Paddle 运行时与 OCR 模型，整条 OCR 依赖链排除
    $pyInstallerArgs += @(
        '--exclude-module','paddle',
        '--exclude-module','paddleocr',
        '--exclude-module','paddlex',
        '--exclude-module','cv2',
        '--exclude-module','scipy',
        '--exclude-module','sklearn',
        '--exclude-module','pandas',
        '--exclude-module','hf_xet',
        '--exclude-module','tokenizers',
        '--exclude-module','shapely',
        '--exclude-module','pyclipper',
        '--exclude-module','imgaug'
    )
} else {
    $pyInstallerArgs += @(
        '--collect-all','paddle','--collect-all','paddleocr','--collect-all','paddlex',
        '--copy-metadata','opencv-contrib-python',
        '--copy-metadata','pyclipper',
        '--copy-metadata','python-bidi',
        '--copy-metadata','shapely',
        '--add-data',"$manifest;models",
        '--add-data',"$(Join-Path $project 'models\PP-OCRv5_mobile_det');models\PP-OCRv5_mobile_det",
        '--add-data',"$(Join-Path $project 'models\PP-OCRv5_mobile_rec');models\PP-OCRv5_mobile_rec"
    )
}
$pyInstallerArgs += @(
    '--collect-all','pypdfium2','--collect-all','PIL',
    '--copy-metadata','imagesize',
    '--copy-metadata','pypdfium2',
    '--add-data',"$templates;templates",
    '--add-data',"$(Join-Path $project 'assets');assets",
    '--add-data',"$buildInfo;.",
    (Join-Path $project 'run_app.py')
)
Push-Location $project
try {
    & $python @pyInstallerArgs
    if ($LASTEXITCODE -ne 0) { throw "PyInstaller failed with exit code $LASTEXITCODE" }
    $licenses = Join-Path $out 'licenses'
    New-Item -ItemType Directory -Path $licenses -Force | Out-Null
    $site = Join-Path $project '.venv\Lib\site-packages'
    $licenseFiles = Get-ChildItem -LiteralPath $site -Directory -Filter '*.dist-info' | ForEach-Object {
        $packageInfo = $_
        Get-ChildItem -LiteralPath $packageInfo.FullName -File -Recurse | Where-Object {
            $_.Name -match '^(LICENSE|COPYING|NOTICE)([-_.].*)?$'
        } | ForEach-Object {
            [pscustomobject]@{
                Source = $_.FullName
                Destination = Join-Path (Join-Path $licenses $packageInfo.Name) $_.FullName.Substring($packageInfo.FullName.Length + 1)
            }
        }
    }
    foreach ($licenseFile in $licenseFiles) {
        $licenseDirectory = Split-Path -Parent $licenseFile.Destination
        New-Item -ItemType Directory -Path $licenseDirectory -Force | Out-Null
        Copy-Item -LiteralPath $licenseFile.Source -Destination $licenseFile.Destination
    }
    if (-not $Lite) {
        Copy-Item -LiteralPath (Join-Path $site 'paddlex-3.3.13.dist-info\licenses\LICENSE') -Destination (Join-Path $licenses 'OCR-MODEL-Apache-2.0.txt')
    }
    Copy-Item -LiteralPath (Join-Path $project 'README.md') -Destination $out
    $portableTemplates = Join-Path $project 'portable_templates'
    if (Test-Path -LiteralPath $portableTemplates) {
        $portableTarget = Join-Path $out 'templates'
        New-Item -ItemType Directory -Path $portableTarget -Force | Out-Null
        Copy-Item -Path (Join-Path $portableTemplates '*') -Destination $portableTarget -Recurse -Force
    }
}
finally {
    Pop-Location
    Remove-Item -LiteralPath $buildInfo -Force -ErrorAction SilentlyContinue
}
Write-Output "Portable app: $out"
exit 0
