# Windows PowerShell 5.1. Keep this script ASCII and pass paths via parameters.
param(
    [Parameter(Mandatory)][ValidateSet('preview','copy','roundtrip')][string]$Action,
    [Parameter(Mandatory)][string]$Source,
    [string]$Destination,
    [int]$Page = 1,
    [int]$ShapeId = 0
)
$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [System.Text.UTF8Encoding]::new($false)
$app = $null
$deck = $null
$keep = $false
$stage = 'connect'
try {
    $app = New-Object -ComObject PowerPoint.Application
    $stage = 'open'
    $window = if ($Action -eq 'copy') { -1 } else { 0 }
    # ReadOnly, Untitled, WithWindow. Never attach to the user's active deck.
    $deck = $app.Presentations.Open($Source, -1, -1, $window)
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
    } else {
        $stage = 'locate'
        $shapes = $deck.Slides.Item($Page).Shapes
        $target = $null
        for ($i = 1; $i -le $shapes.Count; $i++) {
            $candidate = $shapes.Item($i)
            if ($candidate.Id -eq $ShapeId) {
                if ($null -ne $target) { throw 'Ambiguous shape ID' }
                $target = $candidate
            }
        }
        if ($null -eq $target) { throw "Shape $ShapeId not found on slide $Page" }
        $stage = 'copy'
        $target.Copy()
        # Delayed clipboard formats may depend on this document until paste.
        $keep = $true
    }
    Write-Output ("PowerPoint " + $app.Version + " " + $Action + " OK")
} catch {
    [Console]::Error.WriteLine(('{0} HRESULT=0x{1:X8} {2}' -f $stage, $_.Exception.HResult, $_.Exception.Message))
    exit 1
} finally {
    if (($null -ne $deck) -and (-not $keep)) { $deck.Close() }
    # PowerPoint may share a process with user documents. Never call Quit().
}
