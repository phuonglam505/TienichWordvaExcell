$ErrorActionPreference = "Stop"
$Root = Split-Path -Parent $PSScriptRoot
$Version = "202701.01"
$Dist = Join-Path $Root "dist"
$ReleaseDir = Join-Path $Dist "GitHub-Release"

Write-Host "=== [1/7] Validate Ribbon XML schemas ===" -ForegroundColor Cyan
$xsdPath = Join-Path $Root "assets\data\customui14.xsd"
foreach ($rib in @("src\TienIchOffice.Word\ribbon.xml", "src\TienIchOffice.Excel\ribbon.xml")) {
    $fullRib = Join-Path $Root $rib
    $settings = New-Object System.Xml.XmlReaderSettings
    $settings.ValidationType = [System.Xml.ValidationType]::Schema
    $settings.Schemas.Add("http://schemas.microsoft.com/office/2009/07/customui", $xsdPath) | Out-Null
    $errors = New-Object System.Collections.Generic.List[string]
    $settings.add_ValidationEventHandler({ param($s,$e) $errors.Add($e.Message) })
    $reader = [System.Xml.XmlReader]::Create($fullRib, $settings)
    while ($reader.Read()) {}
    $reader.Close()
    if ($errors.Count -gt 0) { throw "Ribbon XML schema error in ${rib}: $($errors -join '; ')" }
    Write-Host "  OK: $rib"
}

Write-Host "=== [2/7] Build Core, Word, Excel, Updater ===" -ForegroundColor Cyan
dotnet build (Join-Path $Root "src\TienIchOffice.Core\TienIchOffice.Core.csproj") -c Release
if ($LASTEXITCODE -ne 0) { throw "Core build failed" }
dotnet build (Join-Path $Root "src\TienIchOffice.Word\TienIchOffice.Word.csproj") -c Release
if ($LASTEXITCODE -ne 0) { throw "Word build failed" }
dotnet build (Join-Path $Root "src\TienIchOffice.Excel\TienIchOffice.Excel.csproj") -c Release
if ($LASTEXITCODE -ne 0) { throw "Excel build failed" }
dotnet build (Join-Path $Root "src\TienIchOffice.Updater\TienIchOffice.Updater.csproj") -c Release
if ($LASTEXITCODE -ne 0) { throw "Updater build failed" }

Write-Host "=== [3/7] Run Core Unit Tests ===" -ForegroundColor Cyan
dotnet test (Join-Path $Root "src\TienIchOffice.Tests\TienIchOffice.Tests.csproj") -c Release --verbosity normal
if ($LASTEXITCODE -ne 0) { throw "Unit tests failed" }

Write-Host "=== [4/7] Clean old releases & Build Setup EXEs (Word, Excel, Suite) ===" -ForegroundColor Cyan
New-Item -ItemType Directory -Force -Path $ReleaseDir | Out-Null
Get-ChildItem $ReleaseDir -File -ErrorAction SilentlyContinue | Remove-Item -Force
$setupProj = Join-Path $Root "src\TienIchOffice.Setup\TienIchOffice.Setup.csproj"

foreach ($mode in @("Word", "Excel", "Suite")) {
    dotnet build $setupProj -c Release "-p:SetupMode=$mode" "-p:SetupVersion=$Version" --no-incremental
    if ($LASTEXITCODE -ne 0) { throw "Setup ($mode) build failed" }
    $exeName = if ($mode -eq "Word") { "CaiDat-TienIchWord-$Version-Setup.exe" }
               elseif ($mode -eq "Excel") { "CaiDat-TienIchExcel-$Version-Setup.exe" }
               else { "CaiDat-TienIchOffice-$Version-Setup.exe" }
    $srcExe = Join-Path $Root "src\TienIchOffice.Setup\bin\Release\net48\$exeName"
    Copy-Item $srcExe (Join-Path $ReleaseDir $exeName) -Force
    Write-Host "  Packaged: $exeName ($((Get-Item $srcExe).Length) bytes)"
}

Write-Host "=== [5/7] Package source archive ===" -ForegroundColor Cyan
$zipPath = Join-Path $ReleaseDir "MaNguon-TienIchOffice-v$Version.zip"
Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem
$zip = [System.IO.Compression.ZipFile]::Open($zipPath, [System.IO.Compression.ZipArchiveMode]::Create)
try {
    $files = Get-ChildItem $Root -Recurse -File | Where-Object {
        $rel = $_.FullName.Substring($Root.Length + 1)
        $rel -notmatch '^(\.git|dist)(\\|$)' -and $rel -notmatch '\\(bin|obj|TestResults)(\\|$)'
    }
    foreach ($f in $files) {
        $rel = $f.FullName.Substring($Root.Length + 1) -replace '\\', '/'
        [System.IO.Compression.ZipFileExtensions]::CreateEntryFromFile($zip, $f.FullName, "TienIchOffice/$rel", [System.IO.Compression.CompressionLevel]::Optimal) | Out-Null
    }
} finally { $zip.Dispose() }
Write-Host "  Packaged: $(Split-Path -Leaf $zipPath) ($((Get-Item $zipPath).Length) bytes)"

Write-Host "=== [6/7] Generate latest.json ===" -ForegroundColor Cyan
$wordExe = Join-Path $ReleaseDir "CaiDat-TienIchWord-$Version-Setup.exe"
$excelExe = Join-Path $ReleaseDir "CaiDat-TienIchExcel-$Version-Setup.exe"
$suiteExe = Join-Path $ReleaseDir "CaiDat-TienIchOffice-$Version-Setup.exe"

$manifest = [ordered]@{
    wordVersion    = $Version
    wordInstaller  = [System.IO.Path]::GetFileName($wordExe)
    wordSha256     = (Get-FileHash $wordExe -Algorithm SHA256).Hash.ToLowerInvariant()
    wordNotes      = "Phiên bản $Version (phát triển đồng bộ C# .NET 4.8): giao diện hiện đại hỗ trợ DPI cao, VietQR xem trước trực tiếp (SVG), tìm nhanh ngân hàng, trình cập nhật mới xem ghi chú phát hành & tốc độ tải."
    excelVersion   = $Version
    excelInstaller = [System.IO.Path]::GetFileName($excelExe)
    excelSha256    = (Get-FileHash $excelExe -Algorithm SHA256).Hash.ToLowerInvariant()
    excelNotes     = "Phiên bản $Version (C# Excel-DNA .xll 32/64-bit): 15 công thức UDF có IntelliSense, VietQR xem trước SVG, bảng tỷ giá Vietcombank lọc nhanh, tra cứu MST/địa chỉ/CCCD, tự động thay thế .xlam cũ."
    suiteInstaller = [System.IO.Path]::GetFileName($suiteExe)
    suiteSha256    = (Get-FileHash $suiteExe -Algorithm SHA256).Hash.ToLowerInvariant()
    publishedAt    = (Get-Date).ToUniversalTime().ToString("yyyy-MM-ddTHH:mm:ssZ")
}
[System.IO.File]::WriteAllText((Join-Path $ReleaseDir "latest.json"), ($manifest | ConvertTo-Json -Depth 4) + "`n", (New-Object System.Text.UTF8Encoding($false)))

Write-Host "=== [7/7] Build Summary ===" -ForegroundColor Green
Get-ChildItem $ReleaseDir | Format-Table Name, Length, LastWriteTime -AutoSize
