# Collect notices from the dependency sources pinned in Cargo.lock.
param([string]$Destination="THIRD_PARTY_NOTICES.md")
$ErrorActionPreference = "Stop"
$hostTriple = (rustc -vV | Select-String "^host: ").Line.Substring(6)
$meta = cargo metadata --locked --offline --format-version 1 --filter-platform $hostTriple | ConvertFrom-Json
if ($LASTEXITCODE -ne 0) { throw "Execute cargo build --locked antes de gerar os avisos." }
$output = [System.Text.StringBuilder]::new()
[void]$output.AppendLine("# ECAN Logger • Rust")
[void]$output.AppendLine("O aplicativo é distribuído sob a licença MIT. Os componentes externos conservam suas próprias licenças. Versões registradas no Cargo.lock para $hostTriple. Os links de fonte apontam para os pacotes originais, incluindo a biblioteca serialport sem alterações. O executável da Ebyte não é distribuído.")
$texts = [ordered]@{}
foreach ($pkg in $meta.packages) {
    if (!$pkg.source) {continue}
    $id = "$($pkg.name) $($pkg.version)"
    [void]$output.AppendLine("- [$id](https://crates.io/crates/$($pkg.name)/$($pkg.version)) — $($pkg.license)")
    $root = Split-Path $pkg.manifest_path
    $files = Get-ChildItem -LiteralPath $root -File | Where-Object { $_.Name -match '^(license|licence|copying|notice|copyright|unlicense)' }
    if ($pkg.name -eq 'epaint_default_fonts') {
        $files = @(Get-ChildItem -LiteralPath $root -File -Recurse -Filter '*.txt')
    }
    foreach ($file in $files) {
        $hash = (Get-FileHash -LiteralPath $file.FullName).Hash
        if (!$texts.Contains($hash)) {
            $texts[$hash] = @{names=@(); text=[IO.File]::ReadAllText($file.FullName)}
        }
        $texts[$hash].names += "$id ($($file.Name))"
    }
}
foreach ($entry in $texts.Values) {
    [void]$output.AppendLine()
    [void]$output.AppendLine("## " + ($entry.names -join ", "))
    [void]$output.AppendLine('~~~~text')
    [void]$output.AppendLine($entry.text)
    [void]$output.AppendLine('~~~~')
}
[IO.File]::WriteAllText((Join-Path (Get-Location) $Destination),$output.ToString())
