param(
    [string]$Version = "202701.01",
    [switch]$SkipSetupBuild
)

$ErrorActionPreference = "Stop"

$Root = Split-Path -Parent $PSScriptRoot
$WebCore = Join-Path $Root "src\TienIchOffice.WebCore"
$OoSrc = Join-Path $Root "src\TienIchOffice.OnlyOffice"
$WpsSrc = Join-Path $Root "src\TienIchOffice.WpsExcel"
$WebSetupProj = Join-Path $Root "src\TienIchOffice.WebSetup\TienIchOffice.WebSetup.csproj"
$ExcelIcons = Join-Path $Root "assets\icons\excel"
$BrandIcon = Join-Path $Root "assets\branding\TienIchExcel-Icon.png"

$BuildDir = Join-Path $Root "build"
$OoStage = Join-Path $BuildDir "staging-onlyoffice"
$WpsStage = Join-Path $BuildDir "staging-wps"
$DistDir = Join-Path $Root "dist\Web-Addins"

New-Item -ItemType Directory -Force -Path $BuildDir, $DistDir | Out-Null

function New-CleanZipFromDir {
    param(
        [string]$SourceDir,
        [string]$ZipPath
    )
    Add-Type -AssemblyName System.IO.Compression
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    if (Test-Path $ZipPath) { Remove-Item -Force $ZipPath }

    $fullBase = (Resolve-Path $SourceDir).Path.TrimEnd('\', '/') + '\'
    $zip = [System.IO.Compression.ZipFile]::Open($ZipPath, [System.IO.Compression.ZipArchiveMode]::Create)
    try {
        Get-ChildItem -Path $SourceDir -Recurse -File | ForEach-Object {
            $rel = $_.FullName.Substring($fullBase.Length).Replace('\', '/')
            [System.IO.Compression.ZipFileExtensions]::CreateEntryFromFile($zip, $_.FullName, $rel, [System.IO.Compression.CompressionLevel]::Optimal) | Out-Null
        }
    }
    finally {
        $zip.Dispose()
    }
}

Write-Host "=== [1/5] Generating offline WebCore datasets ===" -ForegroundColor Cyan
python (Join-Path $Root "scripts\generate-web-data.py")
if ($LASTEXITCODE -ne 0) { throw "generate-web-data.py failed." }

Write-Host "=== [2/5] Staging ONLYOFFICE Spreadsheets plugin ===" -ForegroundColor Cyan
if (Test-Path $OoStage) { Remove-Item -Recurse -Force $OoStage }
New-Item -ItemType Directory -Force -Path (Join-Path $OoStage "data"), (Join-Path $OoStage "resources\icons") | Out-Null

Copy-Item -Path (Join-Path $OoSrc "*") -Destination $OoStage -Recurse -Force
Copy-Item -Path (Join-Path $WebCore "core.js"), (Join-Path $WebCore "ui-panel.js"), (Join-Path $WebCore "ui-shared.css") -Destination $OoStage -Force
Copy-Item -Path (Join-Path $WebCore "data\*-data.js") -Destination (Join-Path $OoStage "data") -Force
Copy-Item -Path $BrandIcon -Destination (Join-Path $OoStage "icon.png") -Force
Copy-Item -Path (Join-Path $ExcelIcons "*.png") -Destination (Join-Path $OoStage "resources\icons") -Force
Copy-Item -Path (Join-Path $ExcelIcons "unitNumber.png") -Destination (Join-Path $OoStage "resources\icons\btnFormulas.png") -Force

$OoPluginPath = Join-Path $DistDir "TienIchExcel-OnlyOffice-v$Version.plugin"
New-CleanZipFromDir -SourceDir $OoStage -ZipPath $OoPluginPath
Write-Host "  -> $OoPluginPath"

Write-Host "=== [3/5] Staging WPS Spreadsheets JS Add-in ===" -ForegroundColor Cyan
if (Test-Path $WpsStage) { Remove-Item -Recurse -Force $WpsStage }
New-Item -ItemType Directory -Force -Path (Join-Path $WpsStage "data"), (Join-Path $WpsStage "images"), (Join-Path $WpsStage "js") | Out-Null

Copy-Item -Path (Join-Path $WpsSrc "*") -Destination $WpsStage -Recurse -Force
Copy-Item -Path (Join-Path $WebCore "core.js"), (Join-Path $WebCore "ui-panel.js"), (Join-Path $WebCore "ui-shared.css") -Destination $WpsStage -Force
Copy-Item -Path (Join-Path $WebCore "data\*-data.js") -Destination (Join-Path $WpsStage "data") -Force
Copy-Item -Path (Join-Path $OoSrc "LICENSE-GPL-2.0.txt"), (Join-Path $OoSrc "NOTICE-UniKey.md") -Destination $WpsStage -Force
Copy-Item -Path (Join-Path $ExcelIcons "*.png") -Destination (Join-Path $WpsStage "images") -Force
Copy-Item -Path (Join-Path $ExcelIcons "mnuDoiCase.png") -Destination (Join-Path $WpsStage "images\btnUniKey.png") -Force
Copy-Item -Path (Join-Path $ExcelIcons "unitNumber.png") -Destination (Join-Path $WpsStage "images\btnFormulas.png") -Force
Copy-Item -Path (Join-Path $ExcelIcons "btnQRCode.png") -Destination (Join-Path $WpsStage "images\btnOpenBarcodePanel.png") -Force

$WpsZipPath = Join-Path $DistDir "TienIchExcel-WPS-v$Version.zip"
New-CleanZipFromDir -SourceDir $WpsStage -ZipPath $WpsZipPath
Write-Host "  -> $WpsZipPath"

Write-Host "=== [4/5] Running Node.js unit & host-bridge tests ===" -ForegroundColor Cyan
node --test (Join-Path $WebCore "tests\webcore.test.js") (Join-Path $WebCore "tests\bridge.test.js")
if ($LASTEXITCODE -ne 0) { throw "Node.js tests failed." }

if (-not $SkipSetupBuild) {
    Write-Host "=== [5/5] Building 1-click Windows Setup EXEs ===" -ForegroundColor Cyan
    foreach ($mode in @("OnlyOffice", "Wps")) {
        $label = if ($mode -eq "OnlyOffice") { "OnlyOffice" } else { "WPS" }
        dotnet build $WebSetupProj -c Release -p:WebSetupMode=$mode -p:SetupVersion=$Version --nologo
        if ($LASTEXITCODE -ne 0) { throw "dotnet build failed for WebSetupMode=$mode" }

        $exeName = "CaiDat-TienIchExcel-$label-$Version-Setup.exe"
        $builtExe = Join-Path $Root "src\TienIchOffice.WebSetup\bin\Release\net48\$exeName"
        if (-not (Test-Path $builtExe)) { throw "Expected installer not found: $builtExe" }
        Copy-Item -Path $builtExe -Destination (Join-Path $DistDir $exeName) -Force
        Write-Host "  -> $(Join-Path $DistDir $exeName)"
    }
}

Write-Host "`n=== Build Complete ===" -ForegroundColor Green
Get-ChildItem $DistDir | Select-Object Name, @{Name='SizeKB';Expression={[math]::Round($_.Length / 1KB, 1)}} | Format-Table -AutoSize
