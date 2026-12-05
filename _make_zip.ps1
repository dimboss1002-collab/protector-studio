# Сборка чистого архива C:\agents\protector-studio-ready.zip
Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem

$root  = "C:\agents\protector-studio"
$dest  = "C:\agents\protector-studio-ready.zip"
$skipDirs = @("\backups\", "\.git\", "\avito_profile\", "\__pycache__\", "\node_modules\")
$skipFilePatterns = @("*.log", "*.pyc", "*.lock", "*.zip")

if (Test-Path -LiteralPath $dest) { Remove-Item -LiteralPath $dest -Force }

$files = Get-ChildItem -LiteralPath $root -Recurse -Force -File -ErrorAction SilentlyContinue | Where-Object {
    $full = $_.FullName
    $rel  = $full.Substring($root.Length)
    $skip = $false
    foreach ($d in $skipDirs) { if ($rel -like "*$d*") { $skip = $true; break } }
    if (-not $skip) {
        if ($rel -like "*\__pycache__\*") { $skip = $true }
        elseif ($_.Name -like "*.log" -or $_.Name -like "*.pyc" -or $_.Name -like "*.lock" -or $_.Name -like "*.zip") { $skip = $true }
    }
    -not $skip
}

Write-Host "Файлов к упаковке: $($files.Count)"
$zip = [System.IO.Compression.ZipFile]::Open($dest, [System.IO.Compression.ZipArchiveMode]::Create)
$i = 0
try {
    foreach ($f in $files) {
        $entryName = $f.FullName.Substring($root.Length + 1).Replace("\", "/")
        [void][System.IO.Compression.ZipFileExtensions]::CreateEntryFromFile(
            $zip, $f.FullName, $entryName, [System.IO.Compression.CompressionLevel]::Optimal)
        $i++
        if ($i % 2000 -eq 0) { Write-Host "  $i / $($files.Count)" }
    }
} finally {
    $zip.Dispose()
}

$size = (Get-Item -LiteralPath $dest).Length
Write-Host ("ГОТОВО: {0} ({1:N1} MB), файлов: {2}" -f $dest, ($size/1MB), $files.Count)
