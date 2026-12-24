# Asks Word where the pages fall. Run by Start-Preflight.ps1 as its own process,
# so a stuck Word can be stopped without stopping the report.
#
# WorkDir holds temporary copies named 0.docx, 1.docx, ... Each result is written
# next to its copy as 0.json, 1.json, ...
#
# Word safety: this only ever uses a Word that it started itself. If it can't
# prove that, it stops without touching anything.
# Keep this file plain ASCII.
param([Parameter(Mandatory = $true)][string]$WorkDir)
$ErrorActionPreference = 'Stop'

function Save-Json($Value, [string]$Name) {
    # Write, then rename, so the reader never sees half a file.
    $tmp = Join-Path $WorkDir "$Name.tmp"
    [IO.File]::WriteAllText($tmp, (ConvertTo-Json $Value -Depth 5 -Compress), (New-Object Text.UTF8Encoding($false)))
    [IO.File]::Move($tmp, (Join-Path $WorkDir $Name))
}

function Get-WordIds { return @(Get-Process -Name WINWORD -ErrorAction SilentlyContinue | ForEach-Object { $_.Id }) }

Add-Type -Namespace DocPreflight -Name Native -MemberDefinition '[DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint processId);'

$app = $null
$owned = $false
try {
    $before = Get-WordIds
    $app = New-Object -ComObject Word.Application
    $doubt = 'Could not confirm that Word started separately from any Word window you have open.'
    if ($app.Visible -or $app.Documents.Count -ne 0) { throw $doubt }
    # Find out which process this Word is by asking who owns the window of a blank
    # document. It must be a process that wasn't there before. (The window is never
    # seen, because this Word as a whole is hidden.)
    $blank = $app.Documents.Add()
    $id = [uint32]0
    [void][DocPreflight.Native]::GetWindowThreadProcessId([IntPtr]$blank.Windows.Item(1).Hwnd, [ref]$id)
    $blank.Close([ref]0)
    $proc = Get-Process -Id $id -ErrorAction SilentlyContinue
    if (-not $proc -or $proc.ProcessName -ne 'WINWORD' -or $before -contains $proc.Id) { throw $doubt }
    $owned = $true
    Save-Json @{ Id = $proc.Id; Started = $proc.StartTime.Ticks } 'word.json'

    $app.DisplayAlerts = 0
    $app.AutomationSecurity = 3     # macros off
    $app.ScreenUpdating = $false

    foreach ($file in (Get-ChildItem -LiteralPath $WorkDir -Filter '*.docx' | Sort-Object { [int]$_.BaseName })) {
        $doc = $null
        try {
            # Read-only, not added to recent files, never visible. The dummy password makes
            # a protected file raise an error instead of a prompt nobody can see.
            $doc = $app.Documents.Open($file.FullName, $false, $true, $false, 'x', 'x', $false, 'x', 'x', 0, 0, $false)
            $doc.Repaginate()
            $pages = $doc.ComputeStatistics(2)
            # Do not use GoTo here: it crashes Word 16.0.20625 when the window is hidden.
            # Each paragraph gives two positions: its start and its end.
            $paras = @(foreach ($p in $doc.Paragraphs) {
                $r = $p.Range
                @{ Text = $r.Text; Start = 1; End = 1; From = $r.Start; To = [Math]::Max($r.Start, $r.End - 1) }
            })
            $spots = @(foreach ($p in $paras) { $p.From; $p.To })
            # Page numbers only go up, so a binary search finds where each page begins.
            $lowest = 0
            for ($n = 2; $n -le $pages; $n++) {
                $lo = $lowest; $hi = $spots.Count
                while ($lo -lt $hi) {
                    $mid = [Math]::Floor(($lo + $hi) / 2)
                    if ($doc.Range($spots[$mid], $spots[$mid]).Information(3) -ge $n) { $hi = $mid } else { $lo = $mid + 1 }
                }
                $lowest = $lo
                for ($i = [Math]::Floor($lo / 2); $i -lt $paras.Count; $i++) {
                    if (2 * $i -ge $lo) { $paras[$i].Start = $n }
                    if (2 * $i + 1 -ge $lo) { $paras[$i].End = $n }
                }
            }
            Save-Json @{ Ok = $true; Error = ''; Pages = $pages; Paras = @($paras) } "$($file.BaseName).json"
        } catch {
            Save-Json @{ Ok = $false; Error = "Word could not measure this file: $($_.Exception.Message)"; Pages = 0; Paras = @() } "$($file.BaseName).json"
        } finally {
            if ($doc) { $doc.Close([ref]0) }
        }
    }
} catch {
    Save-Json @{ Error = $_.Exception.Message } 'failed.json'
} finally {
    if ($app -and $owned) {
        if ($app.Documents.Count -gt 0) {
            # Windows handed this Word a document the user opened. Show it and leave it running.
            $app.ScreenUpdating = $true
            $app.DisplayAlerts = -1
            $app.Visible = $true
            $app.UserControl = $true
        } else {
            $app.NormalTemplate.Saved = $true
            $app.Quit([ref]0)
        }
    } elseif ($app -and -not $app.Visible -and $app.Documents.Count -eq 0) {
        # Hidden and empty, so it can't be a Word that the user is using.
        $app.Quit([ref]0)
    }
    if ($app) { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($app) }
    $app = $null
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
}
