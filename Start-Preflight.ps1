# Document Preflight: checks the selected .docx files and opens a report.
#
# The Send To shortcut runs this with every selected file. It never changes a
# document: it reads each one, and Word only ever sees a temporary copy.
# Rules are in rules.psd1. Keep this file plain ASCII.
[CmdletBinding(PositionalBinding = $false)]
param(
    [Parameter(ValueFromRemainingArguments = $true)][string[]]$Path,
    # For the tests: don't open the report, use other folders, and save the results as data.
    [switch]$NoOpen,
    [string]$DataDir,
    [string]$RulesFile,
    [string]$ResultFile
)
$ErrorActionPreference = 'Stop'
$ProgressPreference = 'SilentlyContinue'
# Set here, not above: Windows PowerShell 5.1 leaves $PSScriptRoot empty while binding parameters.
if (-not $DataDir) { $DataDir = Join-Path $env:LOCALAPPDATA 'document-preflight' }
if (-not $RulesFile) { $RulesFile = Join-Path $PSScriptRoot 'rules.psd1' }

# ---------------------------------------------------------------------------
# Page measurement, in a separate process
# ---------------------------------------------------------------------------

function Read-Json([string]$File) { return ([IO.File]::ReadAllText($File) | ConvertFrom-Json) }

function Stop-OurWord([string]$WorkDir) {
    $f = Join-Path $WorkDir 'word.json'
    if (-not (Test-Path -LiteralPath $f)) { return }
    $w = Read-Json $f
    $p = Get-Process -Id $w.Id -ErrorAction SilentlyContinue
    # Same process, still Word, and still hidden. A visible one may hold the user's document.
    if ($p -and $p.ProcessName -eq 'WINWORD' -and $p.StartTime.Ticks -eq $w.Started -and $p.MainWindowHandle -eq 0) {
        Stop-Process -Id $p.Id -Force
        [void]$p.WaitForExit(5000)
    }
}

function Get-Measurements([string]$WorkDir, [int]$Count, [int]$Timeout) {
    $ps = Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe'
    $script = Join-Path $PSScriptRoot 'Measure-Pages.ps1'
    $child = Start-Process $ps -WindowStyle Hidden -PassThru -ArgumentList "-NoProfile -ExecutionPolicy Bypass -File `"$script`" -WorkDir `"$WorkDir`""
    $done = -1; $clock = [Diagnostics.Stopwatch]::StartNew(); $why = 'Word stopped before reaching this file.'
    while (-not $child.WaitForExit(200)) {
        $n = @(Get-ChildItem -LiteralPath $WorkDir -Filter '*.json').Count
        if ($n -ne $done) { $done = $n; $clock.Restart() }      # the limit is per document
        if ($clock.Elapsed.TotalSeconds -gt $Timeout) {
            $why = "Word didn't respond within $Timeout seconds."
            Stop-Process -Id $child.Id -Force -ErrorAction SilentlyContinue
            Stop-OurWord $WorkDir
            break
        }
    }
    $failed = Join-Path $WorkDir 'failed.json'
    if (Test-Path -LiteralPath $failed) { $why = (Read-Json $failed).Error }
    for ($i = 0; $i -lt $Count; $i++) {
        $f = Join-Path $WorkDir "$i.json"
        if (Test-Path -LiteralPath $f) { Read-Json $f }
        else { [pscustomobject]@{ Ok = $false; Error = $why; Pages = 0; Paras = @() } }
    }
}

# ---------------------------------------------------------------------------
# Report
# ---------------------------------------------------------------------------

function ConvertTo-Html([string]$s) { return [Net.WebUtility]::HtmlEncode($s) }

function Get-PageLabel($Para) {
    if ($Para.Where -ne 'body') { return $Para.Where }
    if (-not $Para.StartPage) { return 'page ?' }
    if ($Para.StartPage -eq $Para.EndPage) { return "page $($Para.StartPage)" }
    return "pages $($Para.StartPage)-$($Para.EndPage)"
}

# The plain text behind the report's "Copy for Claude" button. Empty when there is nothing to fix.
function Format-ForClaude($Results, [string]$Intro) {
    $out = New-Object Collections.ArrayList
    $clean = @()
    $shown = 25
    foreach ($r in $Results) {
        if (-not $r.Checks.Count) { continue }
        $found = @($r.Checks | Where-Object { $_.Status -in 'fail', 'warn' })
        if (-not $found.Count) { $clean += $r.Name; continue }
        [void]$out.Add("`n## $($r.Name)`nFile: $($r.Path)")
        foreach ($n in $r.Notes) { [void]$out.Add("Note: $n") }
        foreach ($status in 'fail', 'warn') {
            foreach ($c in $found) {
                if ($c.Status -ne $status) { continue }
                [void]$out.Add("`n### $(if ($status -eq 'fail') { 'FAIL' } else { 'WARNING' }): $($c.Name)")
                if ($c.Note) { [void]$out.Add($c.Note) }
                foreach ($g in ($c.Findings | Group-Object Message)) {
                    [void]$out.Add($g.Name)
                    # One entry per line of the document, even if it has the same problem twice.
                    $lines = @($g.Group | Where-Object { $_.Para } | ForEach-Object {
                        $t = ($_.Para.Text -replace '\s*\n\s*', ' ').Trim()
                        if (-not $t) { $t = '(empty line)' }
                        "- $(Get-PageLabel $_.Para)$(if ($_.Match) { ", flagged: $($_.Match)" })$(if ($_.Times -gt 1) { " ($($_.Times) times in this line)" })`n  Line: $t"
                    } | Select-Object -Unique)
                    foreach ($l in ($lines | Select-Object -First $shown)) { [void]$out.Add($l) }
                    if ($lines.Count -gt $shown) { [void]$out.Add("- and $($lines.Count - $shown) more lines with this same problem") }
                }
            }
        }
    }
    if (-not $out.Count) { return '' }
    if ($clean.Count) { [void]$out.Add("`nNo failures or warnings, so leave alone: $($clean -join '; ')") }
    return ("$Intro`n" + ($out -join "`n")).Trim()
}

function Format-Line($Finding) {
    $p = $Finding.Para
    if (-not $p) { return '' }
    $page = Get-PageLabel $p
    $t = $p.Text.Trim()
    if (-not $t) { $t = '(empty line)' }
    $html = $null
    if ($Finding.Match) {
        $at = $t.IndexOf($Finding.Match, [StringComparison]::Ordinal)
        if ($at -ge 0) {
            $html = (ConvertTo-Html $t.Substring(0, $at)) + '<mark>' + (ConvertTo-Html $Finding.Match) + '</mark>' + (ConvertTo-Html $t.Substring($at + $Finding.Match.Length))
        }
    }
    if ($null -eq $html) { $html = ConvertTo-Html $t }
    $html = $html -replace "`t", ' <i class="tab">|</i> ' -replace "`n", '<br>'
    return "<span class=pg>$page</span><span class=ln>$html</span>"
}

function Format-Check($Check) {
    $sb = New-Object Text.StringBuilder
    $word = @{ fail = 'Fail'; warn = 'Warning'; notchecked = 'Not checked' }[$Check.Status]
    [void]$sb.Append("<div class='check $($Check.Status)'><h3><b class=tag>$word</b> $(ConvertTo-Html $Check.Name)</h3>")
    if ($Check.Note) { [void]$sb.Append("<p class=note>$(ConvertTo-Html $Check.Note)</p>") }
    $shown = 5; $total = 0
    foreach ($g in ($Check.Findings | Group-Object Message)) {
        [void]$sb.Append("<p class=msg>$(ConvertTo-Html $g.Name)</p>")
        $lines = @($g.Group | ForEach-Object { Format-Line $_ } | Where-Object { $_ })
        for ($i = 0; $i -lt $lines.Count; $i++) {
            if ($i -eq $shown) { [void]$sb.Append("<details><summary>$($lines.Count - $shown) more</summary>") }
            [void]$sb.Append("<div class=line>$($lines[$i])</div>")
        }
        if ($lines.Count -gt $shown) { [void]$sb.Append('</details>') }
    }
    [void]$sb.Append('</div>')
    return $sb.ToString()
}

function Format-File($R, [bool]$Open) {
    $sb = New-Object Text.StringBuilder
    $tag = if ($Open) { ' open' } else { '' }
    [void]$sb.Append("<details class='file $($R.Status)'$tag><summary><b class=tag>$($R.Label)</b> $(ConvertTo-Html $R.Name) <span class=sub>$(ConvertTo-Html $R.Summary)</span></summary>")
    foreach ($n in $R.Notes) { [void]$sb.Append("<p class=banner>$(ConvertTo-Html $n)</p>") }
    foreach ($status in 'fail', 'warn', 'notchecked') {
        foreach ($c in $R.Checks) { if ($c.Status -eq $status) { [void]$sb.Append((Format-Check $c)) } }
    }
    if ($R.LastParagraph) {
        [void]$sb.Append("<div class='check look'><h3><b class=tag>Read</b> Does the last paragraph end with a call to action?</h3><div class=line>$(Format-Line (New-Finding '' $R.LastParagraph ''))</div></div>")
    }
    $pass = @($R.Checks | Where-Object { $_.Status -eq 'pass' } | ForEach-Object { if ($_.Note) { "$($_.Name) ($($_.Note.TrimEnd('.')))" } else { $_.Name } })
    if ($pass.Count) { [void]$sb.Append("<p class=pass><b class=tag>Pass</b> $(ConvertTo-Html ($pass -join '; '))</p>") }
    [void]$sb.Append('</details>')
    return $sb.ToString()
}

function New-Report($Results, [string]$Problem, [string]$Intro) {
    $css = @'
:root{--bg:#fff;--fg:#1d2327;--dim:#5f6b73;--rule:#dde2e5;--fail:#b3261e;--warn:#8a5a00;--pass:#1b6e3c;--skip:#55606a;--mark:#ffe08a;--soft:#f5f7f8}
@media(prefers-color-scheme:dark){:root{--bg:#16191c;--fg:#e6e9eb;--dim:#9aa5ad;--rule:#30373c;--fail:#ff8a80;--warn:#f0b849;--pass:#6fd39a;--skip:#a9b4bc;--mark:#6b5200;--soft:#1f2428}}
*{box-sizing:border-box}body{margin:0 auto;padding:28px 24px 60px;max-width:900px;background:var(--bg);color:var(--fg);font:15px/1.5 "Segoe UI",system-ui,sans-serif}
h1{font-size:21px;margin:0}h3{font-size:15px;margin:0 0 4px;font-weight:600}.when{color:var(--dim);margin:2px 0 18px}
.tag{font-weight:600}.fail>summary .tag,.fail h3 .tag{color:var(--fail)}.warn>summary .tag,.warn h3 .tag{color:var(--warn)}.pass>summary .tag,p.pass .tag{color:var(--pass)}.notchecked .tag{color:var(--skip)}
.file{border-top:1px solid var(--rule);padding:12px 0}.file>summary{cursor:pointer;font-size:16px;overflow-wrap:anywhere}.sub{color:var(--dim);font-size:14px}
.check{margin:14px 0 0 18px}.msg,.note{margin:4px 0 2px}.note{color:var(--dim)}
.line{display:flex;gap:12px;background:var(--soft);padding:5px 10px;margin:3px 0;border-radius:4px}.pg{flex:0 0 66px;color:var(--dim);font-size:13px;padding-top:1px}.ln{overflow-wrap:anywhere;min-width:0}
mark{background:var(--mark);color:inherit;padding:0 2px;border-radius:2px}.tab{color:var(--dim);font-style:normal}.check details summary{cursor:pointer;color:var(--dim);font-size:14px;margin:3px 0}
.banner{margin:10px 0 0 18px;padding:7px 10px;border:1px solid var(--warn);border-radius:4px}p.pass{margin:14px 0 0 18px;color:var(--dim)}
table{border-collapse:collapse;margin:0 0 20px}td,th{text-align:left;padding:3px 22px 3px 0;border-bottom:1px solid var(--rule);font-weight:400}th{color:var(--dim)}td.n{text-align:right}
.top{display:flex;flex-wrap:wrap;gap:8px 16px;align-items:center;justify-content:space-between}
#copy{font:inherit;font-weight:600;color:var(--bg);background:var(--fg);border:0;border-radius:4px;padding:6px 14px;cursor:pointer}#copy:focus-visible{outline:2px solid var(--warn);outline-offset:2px}
#text{display:block;width:100%;height:220px;margin:10px 0;font:13px/1.45 Consolas,monospace;color:var(--fg);background:var(--soft);border:1px solid var(--rule)}#text[hidden]{display:none}
'@
    # If the browser refuses to copy, the text appears, already selected, to copy by hand.
    $js = @'
(function(){var b=document.getElementById('copy'),t=document.getElementById('text'),was=b.textContent;
function say(s){b.textContent=s;setTimeout(function(){b.textContent=was},2500)}
function old(){t.hidden=false;t.select();var ok=false;try{ok=document.execCommand('copy')}catch(e){}
if(ok){t.hidden=true;say('Copied')}else{b.textContent='Press Ctrl+C to copy'}}
b.onclick=function(){if(navigator.clipboard&&navigator.clipboard.writeText){navigator.clipboard.writeText(t.value).then(function(){say('Copied')},old)}else{old()}}})()
'@
    $sb = New-Object Text.StringBuilder
    [void]$sb.Append("<!DOCTYPE html><html lang=en><head><meta charset=utf-8><meta name=viewport content='width=device-width'><title>Document Preflight</title><style>$css</style></head><body>")
    $failed = @($Results | Where-Object { $_.Status -eq 'fail' }).Count
    $docs = @($Results | Where-Object { $_.Checks.Count }).Count
    $head = if ($Problem) { 'Preflight could not run' } elseif (-not $docs) { 'Nothing was checked' }
        elseif ($failed) { if ($docs -eq 1) { 'This document fails' } else { "$failed of $docs documents fail" } }
        elseif (@($Results | Where-Object { $_.Label -eq 'Incomplete' }).Count) { 'No failures found, but some checks did not run' }
        elseif ($docs -eq 1) { 'This document passes' } else { "All $docs documents pass" }
    $copy = Format-ForClaude $Results $Intro
    $button = if ($copy) { '<button id=copy type=button aria-live=polite>Copy for Claude</button>' } else { '' }
    [void]$sb.Append("<div class=top><h1>$head</h1>$button</div>")
    if ($copy) { [void]$sb.Append("<textarea id=text readonly hidden aria-label='Findings for Claude'>$(ConvertTo-Html $copy)</textarea>") }
    [void]$sb.Append("<p class=when>Document Preflight, $((Get-Date).ToString('MMMM d, yyyy, h:mm tt', [Globalization.CultureInfo]::InvariantCulture)). Page numbers come from Word.</p>")
    if ($Problem) { [void]$sb.Append("<p class=banner style='margin-left:0'>$(ConvertTo-Html $Problem)</p>") }
    if ($docs -gt 2) {
        [void]$sb.Append('<table><tr><th>Check</th><th>Documents</th></tr>')
        foreach ($status in 'fail', 'warn') {
            $all = @($Results | ForEach-Object { $_.Checks } | Where-Object { $_.Status -eq $status } | Group-Object Id | Sort-Object { $_.Count } -Descending)
            foreach ($g in $all) {
                $word = if ($status -eq 'fail') { 'Fail' } else { 'Warning' }
                [void]$sb.Append("<tr class=$status><td><b class=tag style='color:var(--$status)'>$word</b> $(ConvertTo-Html $g.Group[0].Name)</td><td class=n>$($g.Count)</td></tr>")
            }
        }
        [void]$sb.Append('</table>')
    }
    foreach ($r in $Results) { [void]$sb.Append((Format-File $r ($Results.Count -le 2))) }
    if ($copy) { [void]$sb.Append("<script>$js</script>") }
    [void]$sb.Append('</body></html>')
    return $sb.ToString()
}

function Save-Report([string]$Html, [int]$Keep) {
    $dir = Join-Path $DataDir 'reports'
    [void][IO.Directory]::CreateDirectory($dir)
    $file = Join-Path $dir ("preflight-{0:yyyyMMdd-HHmmss-fff}.html" -f (Get-Date))
    [IO.File]::WriteAllText($file, $Html, (New-Object Text.UTF8Encoding($true)))
    Get-ChildItem -LiteralPath $dir -Filter 'preflight-*.html' | Sort-Object Name -Descending | Select-Object -Skip $Keep |
        Remove-Item -Force -ErrorAction SilentlyContinue
    return $file
}

# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------

function New-Skipped([string]$Name, [string]$Why) {
    return [pscustomobject]@{ Name = $Name; Path = ''; Type = ''; Status = 'notchecked'; Label = 'Not checked'; Summary = $Why; Notes = @(); Checks = @(); LastParagraph = $null; Pages = 0 }
}

function Invoke-Preflight([string[]]$Files, $Rules) {
    $results = New-Object Collections.ArrayList
    $jobs = New-Object Collections.ArrayList
    $seen = @{}
    foreach ($f in $Files) {
        if (-not $f -or $seen.ContainsKey($f)) { continue }
        $seen[$f] = $true
        $name = Split-Path -Path $f -Leaf
        if (Test-Path -LiteralPath $f -PathType Container) { [void]$results.Add((New-Skipped $name 'This is a folder.')); continue }
        if ([IO.Path]::GetExtension($f) -ne '.docx') { [void]$results.Add((New-Skipped $name 'Not a .docx file.')); continue }
        if ($name.StartsWith('~$')) { [void]$results.Add((New-Skipped $name 'A temporary file that Word leaves behind.')); continue }
        try {
            $full = (Get-Item -LiteralPath $f -Force).FullName
            $raw = Read-FileBytes $full
            $doc = Read-Docx $raw.Bytes
            [void]$jobs.Add([pscustomobject]@{ Path = $full; Name = $name; Bytes = $raw.Bytes; InUse = $raw.InUse; Doc = $doc; Info = (Get-FileInfoFromName $name $Rules) })
        } catch { [void]$results.Add((New-Skipped $name "Couldn't read this file: $($_.Exception.GetBaseException().Message)")) }
    }

    if ($jobs.Count) {
        $work = Join-Path $DataDir ('work\' + [guid]::NewGuid().ToString('N'))
        [void][IO.Directory]::CreateDirectory($work)
        try {
            for ($i = 0; $i -lt $jobs.Count; $i++) { [IO.File]::WriteAllBytes((Join-Path $work "$i.docx"), $jobs[$i].Bytes) }
            $measures = @(Get-Measurements $work $jobs.Count $Rules.WordTimeoutSeconds)
        } finally { Remove-Item -LiteralPath $work -Recurse -Force -ErrorAction SilentlyContinue }

        $selected = @($jobs | ForEach-Object { $_.Path })
        for ($i = 0; $i -lt $jobs.Count; $i++) {
            $j = $jobs[$i]; $m = $measures[$i]
            $checks = @(Invoke-Checks $j.Path $j.Doc $j.Info $m $Rules $selected)
            $notes = @()
            if ($j.InUse) { $notes += "This file is open in Word or another program. The saved version was checked; unsaved edits weren't." }
            if ($m.Ok) {
                $missing = @(Get-MissingFonts $j.Doc)
                if ($missing.Count) { $notes += "Page checks are unreliable: this PC doesn't have $($missing -join ', '), so Word substituted another font." }
            } else { $notes += "Page numbers are unavailable. $($m.Error)" }
            $nf = @($checks | Where-Object { $_.Status -eq 'fail' }).Count
            $nw = @($checks | Where-Object { $_.Status -eq 'warn' }).Count
            # A resume whose page checks didn't run must not be called a pass.
            $gap = @($checks | Where-Object { $_.Status -eq 'notchecked' -and $_.Id -in '1', '2' }).Count
            $bits = @()
            if ($nf) { $bits += "$nf failed" }
            if ($nw) { $bits += "$nw $(if ($nw -eq 1) { 'warning' } else { 'warnings' })" }
            if ($m.Ok) { $bits += "$($m.Pages) $(if ($m.Pages -eq 1) { 'page' } else { 'pages' })" }
            if ($j.Info.Type -eq 'Other') { $bits += 'not a known type of document, so only the checks for all documents ran' }
            $last = if ($j.Info.Type -eq 'CoverLetter') { Get-LastParagraph $j.Doc $Rules }
            if ($j.Info.Type -eq 'CoverLetter' -and -not $last) { $notes += "Couldn't find the sign-off, so the last paragraph isn't shown." }
            [void]$results.Add([pscustomobject]@{
                Name = $j.Name; Path = $j.Path; Type = $j.Info.Type
                Status = $(if ($nf) { 'fail' } elseif ($gap) { 'notchecked' } else { 'pass' }); Label = $(if ($nf) { 'Fail' } elseif ($gap) { 'Incomplete' } else { 'Pass' })
                Summary = ($bits -join ', '); Notes = $notes; Checks = $checks; LastParagraph = $last; Pages = $m.Pages
            })
        }
    }
    $rank = @{ fail = 0; pass = 1; notchecked = 2 }
    return @($results | Sort-Object { $rank[$_.Status] }, { -@($_.Checks | Where-Object { $_.Status -eq 'fail' }).Count }, Name)
}

$keep = 20
$badRules = $false
try {
    . (Join-Path $PSScriptRoot 'Preflight.Checks.ps1')
    if (-not (Test-Path -LiteralPath $RulesFile)) { $badRules = $true; throw 'rules.psd1 is missing. Copy rules.example.psd1, name the copy rules.psd1, and put your own rules in it.' }
    try { $rules = Import-Rules $RulesFile } catch { $badRules = $true; throw "There's a problem in rules.psd1. $($_.Exception.Message)" }
    $keep = $rules.KeepReports
    $results = @(Invoke-Preflight $Path $rules)
    $problem = if (-not $results.Count) { 'No files were passed in. Select one or more .docx files, then right-click > Send to > Preflight Check.' }
    $html = New-Report $results $problem $rules.CopyForClaude
    if ($ResultFile) {
        $data = @(foreach ($r in $results) {
            [pscustomobject]@{
                Name = $r.Name; Type = $r.Type; Status = $r.Status; Pages = $r.Pages; Notes = @($r.Notes); Summary = $r.Summary
                Last = $(if ($r.LastParagraph) { $r.LastParagraph.Text })
                Checks = @(foreach ($c in $r.Checks) {
                    [pscustomobject]@{ Id = $c.Id; Name = $c.Name; Status = $c.Status; Note = $c.Note
                        Findings = @(foreach ($f in $c.Findings) { [pscustomobject]@{ Message = $f.Message; Match = $f.Match; Page = $(if ($f.Para) { $f.Para.StartPage } else { $null }); Text = $(if ($f.Para) { $f.Para.Text } else { $null }) } }) }
                })
            }
        })
        [IO.File]::WriteAllText($ResultFile, (ConvertTo-Json $data -Depth 8), (New-Object Text.UTF8Encoding($false)))
    }
} catch {
    # The window is hidden, so a failure has to reach the report or a message box.
    # A script's line number helps only when the script is at fault, not the rules file.
    $where = if (-not $badRules) { " (line $($_.InvocationInfo.ScriptLineNumber) of $(Split-Path $_.InvocationInfo.ScriptName -Leaf))" }
    $html = New-Report @() "$($_.Exception.Message)$where"
}
try {
    $file = Save-Report $html $keep
    if ($NoOpen) { $file } else { Start-Process -FilePath $file }
} catch {
    Add-Type -AssemblyName System.Windows.Forms
    [void][Windows.Forms.MessageBox]::Show("Couldn't show the report: $($_.Exception.Message)", 'Document Preflight')
}
