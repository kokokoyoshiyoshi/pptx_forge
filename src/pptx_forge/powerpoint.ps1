# Windows PowerShell 5.1. Keep this script ASCII and pass paths via parameters.
param(
    [Parameter(Mandatory)][ValidateSet('preview','roundtrip')][string]$Action,
    [Parameter(Mandatory)][string]$Source,
    [Parameter(Mandatory)][string]$Destination
)
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [System.Text.UTF8Encoding]::new($false)
$app = $null
$deck = $null
$stage = 'connect'
try {
    $app = New-Object -ComObject PowerPoint.Application
    $stage = 'open'
    # ReadOnly, Untitled, WithWindow. Never attach to the user's active deck.
    $deck = $app.Presentations.Open($Source, -1, -1, 0)
    if ($Action -eq 'roundtrip') {
        $stage = 'save-copy'
        if (-not $Destination -or (Test-Path -LiteralPath $Destination)) { throw 'New destination required' }
        $deck.SaveCopyAs($Destination, 24)
        $deck.Close()
        $deck = $null
        $stage = 'reopen'
        $deck = $app.Presentations.Open($Destination, -1, 0, 0)
        if ($deck.Slides.Count -lt 1) { throw 'Empty presentation' }
    } elseif ($Action -eq 'preview') {
        $height = [int][Math]::Round(1600.0 * $deck.PageSetup.SlideHeight / $deck.PageSetup.SlideWidth)
        for ($i = 1; $i -le $deck.Slides.Count; $i++) {
            $stage = "export-slide-$i"
            $dest = Join-Path $Destination ('slide_{0:D2}.png' -f $i)
            $deck.Slides.Item($i).Export($dest, 'PNG', 1600, $height)
        }
    }
    Write-Output ("PowerPoint " + $app.Version + " " + $Action + " OK")
} catch {
    [Console]::Error.WriteLine(('{0} HRESULT=0x{1:X8} {2}' -f $stage, $_.Exception.HResult, $_.Exception.Message))
    exit 1
} finally {
    if ($null -ne $deck) { $deck.Close() }
    # PowerPoint may share a process with user documents. Never call Quit().
}
