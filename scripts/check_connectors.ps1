# Run with Windows PowerShell 5.1 from the extracted source package.
param([string]$PythonExe, [string]$OutputRoot)
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [System.Text.UTF8Encoding]::new($false)
$root = Split-Path -Parent $PSScriptRoot
if (-not $OutputRoot) { $OutputRoot = Join-Path $root 'outputs' }
$dir = Join-Path $OutputRoot ('connections-' + [guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path $dir | Out-Null
$source = Join-Path $dir 'sample.pptx'
$saved = Join-Path $dir 'moved.pptx'
$log = Join-Path $dir 'check.log'
$deck = $null
$stage = 'build'
Write-Output $dir

function Test-ForgeLinks($presentation, $expectedHeight) {
    $members = $presentation.Slides.Item(1).Shapes.Item(1).GroupItems
    $count = 0
    $oval = $null
    for ($i = 1; $i -le $members.Count; $i++) {
        $shape = $members.Item($i)
        if (($shape.Type -eq 1) -and ($shape.AutoShapeType -eq 9)) {
            $oval = $shape
        }
    }
    if ($null -eq $oval) { throw 'Measurement oval missing' }
    $incoming = 0
    $outgoing = 0
    for ($i = 1; $i -le $members.Count; $i++) {
        $shape = $members.Item($i)
        if ($shape.Connector -ne -1) { continue }
        $count++
        $link = $shape.ConnectorFormat
        if (($link.BeginConnected -ne -1) -or ($link.EndConnected -ne -1)) {
            throw "Detached connector at $i"
        }
        if ($link.BeginConnectedShape.Id -eq $oval.Id) { $outgoing++ }
        if ($link.EndConnectedShape.Id -eq $oval.Id) { $incoming++ }
        if ([Math]::Abs($shape.Height - $expectedHeight) -gt 1.0) {
            throw "Unexpected connector height at $i ($($shape.Height) pt)"
        }
    }
    if (($count -ne 2) -or ($incoming -ne 1) -or ($outgoing -ne 1)) {
        throw "Wrong connections: total=$count in=$incoming out=$outgoing"
    }
    return $oval
}

try {
    Push-Location (Join-Path $root 'src')
    try {
        $buildArgs = @('-m', 'pptx_forge', 'build', (Join-Path $root 'examples\connectors.json'), '--no-profile', '-o', $source)
        if ($PythonExe) { & $PythonExe @buildArgs } else { & py -3 @buildArgs }
        if ($LASTEXITCODE -ne 0) { throw 'Sample generation failed' }
    } finally { Pop-Location }
    $stage = 'open'
    $app = New-Object -ComObject PowerPoint.Application
    "PowerPoint $($app.Version)" | Set-Content $log
    $deck = $app.Presentations.Open($source, -1, -1, 0)
    $stage = 'initial'
    $target = Test-ForgeLinks $deck 0
    $stage = 'move'
    $delta = 24.0 * 72 / 25.4
    $target.Top = $target.Top + $delta
    $null = Test-ForgeLinks $deck $delta
    $stage = 'save'
    $deck.SaveAs($saved, 24)
    $deck.Close()
    $deck = $null
    $stage = 'reopen'
    $deck = $app.Presentations.Open($saved, -1, 0, 0)
    $null = Test-ForgeLinks $deck $delta
    $deck.Slides.Item(1).Export((Join-Path $dir 'after.png'), 'PNG', 1600, 900)
    'PASS: both connectors followed the oval and survived reopening' | Tee-Object -FilePath $log -Append
} catch {
    "FAIL: $stage / $($_.Exception.Message)" | Add-Content $log
    throw
} finally {
    if ($null -ne $deck) {
        $deck.Saved = -1
        $deck.Close()
    }
}
