# Tests for Document Preflight. Builds made-up documents in a new temporary folder,
# plants one fault in each, and checks what the tool reports. It uses the rules in
# rules.example.psd1, never your own rules.psd1. Nothing is installed.
#
#   Test-Preflight.ps1            every test
#   Test-Preflight.ps1 -NoWord    test as if this PC had no Word
#   Test-Preflight.ps1 -Keep      leave the temporary folder, to look at the reports
#
# Exit code: 0 if nothing is wrong, 1 if something is.
# Keep this file plain ASCII.
[CmdletBinding()]
param([switch]$NoWord, [switch]$Keep)
$ErrorActionPreference = 'Stop'
$ProgressPreference = 'SilentlyContinue'
Add-Type -AssemblyName System.IO.Compression
$W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
$Root = Split-Path $PSScriptRoot
$Example = Join-Path $Root 'rules.example.psd1'
$Data = Join-Path ([IO.Path]::GetTempPath()) ('document-preflight-test-' + [guid]::NewGuid().ToString('N').Substring(0, 8))
$Files = Join-Path $Data 'files'
$PowerShell = Join-Path $env:SystemRoot 'System32\WindowsPowerShell\v1.0\powershell.exe'
$ScriptNames = 'Start-Preflight.ps1', 'Preflight.Checks.ps1', 'Measure-Pages.ps1', 'install.ps1', 'uninstall.ps1'

$haveWord = [bool][type]::GetTypeFromProgID('Word.Application')
if (-not $haveWord) { 'Word is not installed, so the tests that need it are skipped.' }
$useWord = $haveWord -and -not $NoWord

# ---------------------------------------------------------------------------
# Running the tool
# ---------------------------------------------------------------------------

# Starts the tool the way the shortcut does, plus the test switches.
function Start-Tool([string]$Label, [string[]]$Paths, [string]$RulesFile = $Example, [string]$Scripts = $Tool) {
    $out = Join-Path $Data "$Label.json"
    $list = ($Paths | ForEach-Object { "`"$_`"" }) -join ' '
    $line = "-NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File `"$Scripts\Start-Preflight.ps1`" -NoOpen -DataDir `"$Data\$Label`" -RulesFile `"$RulesFile`" -ResultFile `"$out`" $list"
    $p = Start-Process $PowerShell -ArgumentList $line -WindowStyle Hidden -PassThru
    [void]$p.Handle
    return [pscustomobject]@{ Process = $p; Out = $out; Dir = (Join-Path $Data $Label) }
}

function Wait-Tool($Run, [int]$Seconds = 280) {
    if (-not $Run.Process.WaitForExit($Seconds * 1000)) { throw 'The tool did not finish in time.' }
    if (-not (Test-Path -LiteralPath $Run.Out)) { return @() }
    $r = [IO.File]::ReadAllText($Run.Out) | ConvertFrom-Json
    return @($r | ForEach-Object { $_ })
}

function Get-Report([string]$Label) {
    return (-join (Get-ChildItem -LiteralPath "$Data\$Label\reports" -Filter *.html -ErrorAction SilentlyContinue | ForEach-Object { [IO.File]::ReadAllText($_.FullName) }))
}

function Get-WordIds { return @(Get-Process -Name WINWORD -ErrorAction SilentlyContinue | ForEach-Object { $_.Id }) }

function Get-Fingerprint([string]$Folder) {
    Get-ChildItem -LiteralPath $Folder -File -ErrorAction SilentlyContinue | ForEach-Object { "$($_.FullName)|$($_.LastWriteTimeUtc.Ticks)|$((Get-FileHash -LiteralPath $_.FullName).Hash)" }
}

function Copy-Scripts([string]$To) {
    [void][IO.Directory]::CreateDirectory($To)
    foreach ($n in $ScriptNames) { Copy-Item -LiteralPath (Join-Path $Root $n) -Destination $To }
}

# Replaces text in a file's contents, and stops if there was nothing to replace.
function Edit-Text([string]$Text, [string]$Pattern, [string]$New) {
    $n = [regex]::Replace($Text, $Pattern, $New)
    if ($n -ceq $Text) { throw "Test setup: nothing matched $Pattern" }
    return $n
}

$script:bad = 0; $script:good = 0; $script:skipped = 0
function Assert([bool]$Ok, [string]$What, [string]$Detail) {
    if ($Ok) { $script:good++; "  ok    $What" } else { $script:bad++; "  WRONG $What  $Detail" }
}
function Skip([string]$What) { $script:skipped++; "  skip  $What (needs Word)" }

# ---------------------------------------------------------------------------
# The made-up documents
# ---------------------------------------------------------------------------

$header = 'Kitchen Management | Menu Planning | Staff Training'
$bullet = 'Planned weekly menus'       # not the last of its run
$lastBullet = 'Trained new cooks'      # last of its run
$closing = 'I would welcome a call next week to talk about the role.'

# Each line is a style, a colon, and the text.
$content = @{
    Resume = @(
        'Normal:Alex Sample', "Normal:$header", 'Normal:Example City | alex@example.com'
        'Section:EXPERIENCE'
        "Normal:Acme Robotics`t2016 - 2024"
        "Normal:Kitchen Manager`t2020 - 2024"
        'Bullet:Planned weekly menus for a cafeteria that serves 400 people a day.'
        'Bullet:Reduced food waste from 9% to 4% by changing the order schedule.'
        'Last:Trained new cooks on food safety.'
        "Normal:Shift Lead`t2016 - 2020"
        'Bullet:Ran the morning shift for a kitchen of 12.'
        'Last:Introduced a checklist that cut opening time by 15 minutes.'
        "Normal:Example Bakery`t2012 - 2016"
        'Normal:Baker'
        'Bullet:Baked bread and pastries for 3 shops.'
        'Last:Tracked supplies and placed orders.'
        'Section:VOLUNTEER WORK'
        "Normal:Example Food Bank`t2015 - 2024"
        'Normal:Volunteer Scheduler'
        'Last:Matched volunteers with open shifts.'
        'Section:EDUCATION'
        "Normal:Example University`t2012"
        'Normal:Bachelor of Arts in History'
        'Section:SKILLS'
        'Normal:Menu planning, food safety, scheduling, inventory'
    )
    CoverLetter = @(
        'Normal:Alex Sample', "Normal:$header", 'Normal:Example City | alex@example.com'
        'Normal:Dear Hiring Manager,'
        'Normal:Please consider me for the Kitchen Manager role at Example Foods.'
        'Normal:At Acme Robotics, I plan weekly menus and train new cooks.'
        "Normal:$closing"
        'Normal:Sincerely,', 'Normal:Alex Sample'
    )
    ThankYou = @(
        'Normal:Alex Sample', "Normal:$header"
        'Normal:Thank you for showing me the kitchen today.'
        'Normal:Sincerely,', 'Normal:Alex Sample'
    )
}

$xmlHead = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
$rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
$pkg = 'http://schemas.openxmlformats.org/package/2006'
$type = 'application/vnd.openxmlformats-officedocument'
$fill = '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>'
$fills = $fill * 3
$lines = ('<a:ln w="6350">' + $fill + '</a:ln>') * 3
$effects = '<a:effectStyle><a:effectLst/></a:effectStyle>' * 3
$colors = -join ('dk1=000000', 'lt1=FFFFFF', 'dk2=333333', 'lt2=EEEEEE', 'accent1=336699', 'accent2=996633', 'accent3=669933', 'accent4=993366', 'accent5=339966', 'accent6=663399', 'hlink=0000FF', 'folHlink=800080' |
    ForEach-Object { $n, $v = $_ -split '='; "<a:$n><a:srgbClr val=`"$v`"/></a:$n>" })

# Every part of a small but complete Word file, except the text.
$baseParts = [ordered]@{
    '[Content_Types].xml' = "$xmlHead<Types xmlns=`"$pkg/content-types`"><Default Extension=`"rels`" ContentType=`"application/vnd.openxmlformats-package.relationships+xml`"/><Default Extension=`"xml`" ContentType=`"application/xml`"/>" +
        "<Override PartName=`"/word/document.xml`" ContentType=`"$type.wordprocessingml.document.main+xml`"/><Override PartName=`"/word/styles.xml`" ContentType=`"$type.wordprocessingml.styles+xml`"/>" +
        "<Override PartName=`"/word/numbering.xml`" ContentType=`"$type.wordprocessingml.numbering+xml`"/><Override PartName=`"/word/theme/theme1.xml`" ContentType=`"$type.theme+xml`"/></Types>"
    '_rels/.rels' = "$xmlHead<Relationships xmlns=`"$pkg/relationships`"><Relationship Id=`"rId1`" Type=`"$rel/officeDocument`" Target=`"word/document.xml`"/></Relationships>"
    'word/_rels/document.xml.rels' = "$xmlHead<Relationships xmlns=`"$pkg/relationships`"><Relationship Id=`"rId1`" Type=`"$rel/styles`" Target=`"styles.xml`"/>" +
        "<Relationship Id=`"rId2`" Type=`"$rel/numbering`" Target=`"numbering.xml`"/><Relationship Id=`"rId3`" Type=`"$rel/theme`" Target=`"theme/theme1.xml`"/></Relationships>"
    'word/styles.xml' = "$xmlHead<w:styles xmlns:w=`"$W`"><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii=`"Calibri`" w:hAnsi=`"Calibri`"/><w:sz w:val=`"22`"/></w:rPr></w:rPrDefault><w:pPrDefault/></w:docDefaults>" +
        '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>' +
        '<w:style w:type="paragraph" w:customStyle="1" w:styleId="Section"><w:name w:val="Section"/><w:basedOn w:val="Normal"/><w:pPr><w:pBdr><w:bottom w:val="single" w:sz="4" w:space="1" w:color="BFBFBF"/></w:pBdr><w:spacing w:before="200" w:after="60"/></w:pPr></w:style>' +
        '<w:style w:type="paragraph" w:customStyle="1" w:styleId="Bullet"><w:name w:val="Bullet"/><w:basedOn w:val="Normal"/><w:pPr><w:numPr><w:numId w:val="1"/></w:numPr></w:pPr></w:style></w:styles>'
    'word/numbering.xml' = "$xmlHead<w:numbering xmlns:w=`"$W`"><w:abstractNum w:abstractNumId=`"0`"><w:multiLevelType w:val=`"hybridMultilevel`"/><w:lvl w:ilvl=`"0`"><w:start w:val=`"1`"/><w:numFmt w:val=`"bullet`"/><w:lvlText w:val=`"-`"/><w:lvlJc w:val=`"left`"/><w:pPr><w:ind w:left=`"360`" w:hanging=`"360`"/></w:pPr></w:lvl></w:abstractNum><w:num w:numId=`"1`"><w:abstractNumId w:val=`"0`"/></w:num></w:numbering>"
    'word/theme/theme1.xml' = "$xmlHead<a:theme xmlns:a=`"http://schemas.openxmlformats.org/drawingml/2006/main`" name=`"Sample`"><a:themeElements><a:clrScheme name=`"Sample`">$colors</a:clrScheme>" +
        '<a:fontScheme name="Sample"><a:majorFont><a:latin typeface="Calibri Light"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont><a:minorFont><a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont></a:fontScheme>' +
        "<a:fmtScheme name=`"Sample`"><a:fillStyleLst>$fills</a:fillStyleLst><a:lnStyleLst>$lines</a:lnStyleLst><a:effectStyleLst>$effects</a:effectStyleLst><a:bgFillStyleLst>$fills</a:bgFillStyleLst></a:fmtScheme></a:themeElements></a:theme>"
}

function ConvertTo-Paragraph([string]$Line) {
    $style, $text = $Line -split ':', 2
    $extra = ''
    if ($style -eq 'Last') { $style = 'Bullet'; $extra = '<w:spacing w:after="120"/>' }
    $runs = ($text -split "`t" | ForEach-Object { "<w:r><w:t xml:space=`"preserve`">$([Security.SecurityElement]::Escape($_))</w:t></w:r>" }) -join '<w:r><w:tab/></w:r>'
    return "<w:p><w:pPr><w:pStyle w:val=`"$style`"/>$extra</w:pPr>$runs</w:p>"
}

# Writes one document. $Change plants the fault.
function New-Document([string]$Kind, [string]$Target, [scriptblock]$Change) {
    $script:parts = [ordered]@{}
    foreach ($k in $baseParts.Keys) { $script:parts[$k] = $baseParts[$k] }
    $body = -join ($content[$Kind] | ForEach-Object { ConvertTo-Paragraph $_ })
    $script:xml = New-Object Xml.XmlDocument
    $script:xml.PreserveWhitespace = $true
    $script:xml.LoadXml("$xmlHead<w:document xmlns:w=`"$W`"><w:body>$body<w:sectPr><w:pgSz w:w=`"12240`" w:h=`"15840`"/><w:pgMar w:top=`"1440`" w:right=`"1440`" w:bottom=`"1440`" w:left=`"1440`" w:header=`"720`" w:footer=`"720`" w:gutter=`"0`"/></w:sectPr></w:body></w:document>")
    $script:ns = New-Object Xml.XmlNamespaceManager($script:xml.NameTable)
    $script:ns.AddNamespace('w', $W)
    if ($Change) { & $Change }
    $script:parts['word/document.xml'] = $script:xml.OuterXml
    $file = [IO.File]::Create($Target)
    $zip = New-Object IO.Compression.ZipArchive($file, 'Create')
    foreach ($k in $script:parts.Keys) {
        $s = $zip.CreateEntry($k).Open()
        $b = [Text.Encoding]::UTF8.GetBytes($script:parts[$k]); $s.Write($b, 0, $b.Length); $s.Dispose()
    }
    $zip.Dispose(); $file.Dispose()
}

# ---------------------------------------------------------------------------
# Planting faults
# ---------------------------------------------------------------------------

function Get-Text($P) { return (-join ($P.SelectNodes('.//w:t', $script:ns) | ForEach-Object { $_.InnerText })) }

function Find-P([string]$Start) {
    foreach ($p in $script:xml.SelectNodes('//w:body//w:p', $script:ns)) { if ((Get-Text $p).StartsWith($Start)) { return $p } }
    throw "Test setup: no paragraph starts with '$Start'."
}

function New-W([string]$Name, [hashtable]$Attr = @{}) {
    $e = $script:xml.CreateElement('w', $Name, $W)
    foreach ($k in $Attr.Keys) { [void]$e.SetAttribute($k, $W, $Attr[$k]) }
    return $e
}

# Adds a paragraph property in the position the file format requires.
function Set-PPr($P, $Node) {
    $order = 'pStyle', 'keepNext', 'keepLines', 'pageBreakBefore', 'numPr', 'pBdr', 'tabs', 'spacing', 'ind', 'rPr'
    $ppr = $P.SelectSingleNode('w:pPr', $script:ns)
    $old = $ppr.SelectSingleNode("w:$($Node.LocalName)", $script:ns)
    if ($old) { [void]$ppr.RemoveChild($old) }
    $at = $order.IndexOf($Node.LocalName)
    $next = $ppr.ChildNodes | Where-Object { $order.IndexOf($_.LocalName) -gt $at } | Select-Object -First 1
    if ($next) { [void]$ppr.InsertBefore($Node, $next) } else { [void]$ppr.AppendChild($Node) }
}

function Set-After([string]$Start, [string]$Value) { Set-PPr (Find-P $Start) (New-W 'spacing' @{ after = $Value }) }
function Add-PageBreak([string]$Start) { Set-PPr (Find-P $Start) (New-W 'pageBreakBefore') }
function Add-RuleLine([string]$Start, [string]$Side) {
    $b = New-W 'pBdr'
    [void]$b.AppendChild((New-W $Side @{ val = 'single'; sz = '4'; space = '2'; color = 'BFBFBF' }))
    Set-PPr (Find-P $Start) $b
}
function Set-KeepSpaces($T) {
    # The prefix must be exactly "xml", or Word won't open the file.
    $a = $script:xml.CreateAttribute('xml', 'space', 'http://www.w3.org/XML/1998/namespace')
    $a.Value = 'preserve'
    [void]$T.Attributes.SetNamedItem($a)
}
function Add-Text([string]$Start, [string]$Text) {
    $t = @((Find-P $Start).SelectNodes('.//w:t', $script:ns))[-1]
    $t.InnerText = $t.InnerText + $Text
}
function Edit-Paragraph([string]$Start, [string]$Pattern, [string]$New) {
    foreach ($t in (Find-P $Start).SelectNodes('.//w:t', $script:ns)) {
        if ($t.InnerText -match $Pattern) { $t.InnerText = $t.InnerText -replace $Pattern, $New; return }
    }
    throw "Test setup: '$Pattern' isn't in the line that starts with '$Start'."
}
function Add-Run([string]$Start, $Prop, [string]$Text, [string]$Wrap) {
    $r = New-W 'r'
    if ($Prop) { $rp = New-W 'rPr'; [void]$rp.AppendChild($Prop); [void]$r.AppendChild($rp) }
    $t = New-W $(if ($Wrap -eq 'del') { 'delText' } else { 't' }); $t.InnerText = $Text
    Set-KeepSpaces $t
    [void]$r.AppendChild($t)
    if ($Wrap) { $x = New-W $Wrap @{ id = '900'; author = 'Test'; date = '2026-01-01T00:00:00Z' }; [void]$x.AppendChild($r); $r = $x }
    [void](Find-P $Start).AppendChild($r)
}
function Add-Comment([string]$Start) {
    $script:parts['word/comments.xml'] = "$xmlHead<w:comments xmlns:w=`"$W`"><w:comment w:id=`"1`" w:author=`"Test`" w:initials=`"T`"><w:p><w:r><w:t>Check this.</w:t></w:r></w:p></w:comment></w:comments>"
    $script:parts['[Content_Types].xml'] = Edit-Text $script:parts['[Content_Types].xml'] '</Types>' "<Override PartName=`"/word/comments.xml`" ContentType=`"$type.wordprocessingml.comments+xml`"/></Types>"
    $script:parts['word/_rels/document.xml.rels'] = Edit-Text $script:parts['word/_rels/document.xml.rels'] '</Relationships>' "<Relationship Id=`"rId4`" Type=`"$rel/comments`" Target=`"comments.xml`"/></Relationships>"
    $r = New-W 'r'
    [void]$r.AppendChild((New-W 'commentReference' @{ id = '1' }))
    [void](Find-P $Start).AppendChild($r)
}
# Copies a bullet many times, so its block runs onto the next page by itself.
function Add-Bullets([string]$Start, [int]$Count) {
    $p = Find-P $Start
    for ($i = $Count; $i -ge 1; $i--) {
        $c = $p.CloneNode($true)
        $c.SelectSingleNode('.//w:t', $script:ns).InnerText = "In week $i, served a new menu."
        [void]$p.ParentNode.InsertAfter($c, $p)
    }
}

# ---------------------------------------------------------------------------
# The cases. Fail and Warn = the checks that must fail or warn; no others may.
# (A letter whose file name has a made-up company also warns that the company isn't
# named. That is ignored unless the case is about it.)
# Note = text that must appear in the notes. Pages = the page count Word must give.
# ---------------------------------------------------------------------------

$cases = New-Object Collections.ArrayList
function Add-Case([string]$Id, [string]$Kind, [string[]]$Fail, [scriptblock]$Change, [string]$Name, [string[]]$Warn = @(), [string]$Note, [int]$Pages = 1, [string]$RulesName = 'example', [switch]$NeedsWord) {
    if (-not $Name) { $Name = "Sample_Alex_$($Kind)_Test-$($Id)_Role.docx" }
    [void]$cases.Add([pscustomobject]@{ Id = $Id; Kind = $Kind; Fail = @($Fail | Where-Object { $_ } | Sort-Object); Warn = @($Warn | Where-Object { $_ } | Sort-Object); Note = $Note; Pages = $Pages
        Name = $Name; Change = $Change; RulesName = $RulesName; NeedsWord = [bool]$NeedsWord; Path = (Join-Path $Files $Name) })
}

Add-Case 'clean-resume' 'Resume' @() $null
Add-Case 'clean-letter' 'CoverLetter' @() $null 'Sample_Alex_CoverLetter_Example-Foods_Kitchen-Manager.docx'
Add-Case 'clean-note' 'ThankYou' @() $null
Add-Case 'pages-2' 'Resume' @() { Add-PageBreak 'VOLUNTEER WORK' } -Pages 2 -NeedsWord
Add-Case 'pages-3' 'Resume' @('1') { Add-PageBreak 'VOLUNTEER WORK'; Add-PageBreak 'EDUCATION' } -Pages 3 -NeedsWord
Add-Case 'block-split' 'Resume' @('2') { Add-PageBreak 'Tracked supplies' } -Pages 2 -NeedsWord
Add-Case 'block-overflow' 'Resume' @('2') { Add-Bullets $bullet 40 } -Pages 2 -NeedsWord
Add-Case 'subrole-split' 'Resume' @('2') { Add-PageBreak 'Shift Lead' } -Pages 2 -NeedsWord
Add-Case 'heading-alone' 'Resume' @('2') { Add-PageBreak 'Example University' } -Pages 2 -NeedsWord
Add-Case 'bullet-last-0' 'Resume' @('3') { Set-After $lastBullet '0' }
Add-Case 'bullet-mid-120' 'Resume' @('3') { Set-After $bullet '120' }
Add-Case 'line-double' 'Resume' @('4') { Add-RuleLine 'Example University' 'top' }
Add-Case 'line-on-bullet' 'Resume' @('4') { Add-RuleLine $bullet 'top' }
Add-Case 'font-text' 'Resume' @('5') { Add-Run $bullet (New-W 'rFonts' @{ ascii = 'Nonexistent Sans'; hAnsi = 'Nonexistent Sans' }) ' More.' } -Note 'unreliable' -NeedsWord
Add-Case 'font-theme' 'Resume' @('5') { $script:parts['word/theme/theme1.xml'] = Edit-Text $script:parts['word/theme/theme1.xml'] '(<a:minorFont><a:latin typeface=")[^"]*"' '${1}Georgia"' }
Add-Case 'font-default' 'CoverLetter' @('5') { $script:parts['word/styles.xml'] = Edit-Text $script:parts['word/styles.xml'] 'w:ascii="Calibri"' 'w:ascii="Arial"' }
Add-Case 'bold-allowed' 'Resume' @() { Add-Run $bullet (New-W 'b') ' More.' }
Add-Case 'bold-on' 'Resume' @('10') { Add-Run $bullet (New-W 'b') ' More.' } -RulesName 'no-bold'
Add-Case 'bold-off' 'Resume' @() { Add-Run $bullet (New-W 'b' @{ val = '0' }) ' More.' } -RulesName 'no-bold'
Add-Case 'name-master' 'Resume' @() $null 'Alex_Sample_Resume.docx'
Add-Case 'name-thanks' 'ThankYou' @() $null 'Sample_Alex_ThankYou_Test-Co_Test-Name.docx'
Add-Case 'name-short' 'Resume' @('6') $null 'Sample_Alex_Resume_CompanyOnly.docx'
Add-Case 'name-odd' 'CoverLetter' @('6') $null "Alex's [draft] cover letter (1).docx"
Add-Case 'header-r' 'Resume' @('7') $null 'Sample_Alex_Resume_Header-Test_Role.docx'
Add-Case 'header-c' 'CoverLetter' @('7') { Edit-Paragraph $header '^' 'Something Else ' } 'Sample_Alex_CoverLetter_Header-Test_Role.docx'
# The old letter differs, but the newest one (_v2) matches, so nothing should fail.
Add-Case 'version-r' 'Resume' @() $null 'Sample_Alex_Resume_Version-Test_Role.docx'
Add-Case 'version-c1' 'CoverLetter' @() { Edit-Paragraph $header '^' 'Old ' } 'Sample_Alex_CoverLetter_Version-Test_Role.docx'
Add-Case 'version-c2' 'CoverLetter' @() $null 'Sample_Alex_CoverLetter_Version-Test_Role_v2.docx'
$n = 0
foreach ($t in 'synergy', 'Synergies', 'think outside the box', 'thinking outside the box', 'references available upon request', 'References available on request', 'powerpoint', 'plan--build') {
    $n++
    Add-Case "banned-$n" 'CoverLetter' @('8') ([scriptblock]::Create("Add-Text 'At Acme Robotics' ' $t'"))
}
Add-Case 'banned-many' 'CoverLetter' @('8') { Add-Text 'At Acme Robotics' ' synergy synergy synergy' }
Add-Case 'banned-split' 'Resume' @('8') { Add-Text $bullet ' syn'; Add-Run $bullet $null 'ergy' }
Add-Case 'banned-ok' 'CoverLetter' @() { Add-Text 'At Acme Robotics' ' PowerPoint, synergistic, outside the box, references, well-known' }
Add-Case 'holder-1' 'CoverLetter' @('9') { Add-Text 'At Acme Robotics' ' [Company]' }
Add-Case 'holder-2' 'ThankYou' @('9') { Add-Text 'Thank you for' ' TODO' }
Add-Case 'deleted-text' 'CoverLetter' @() { Add-Run 'At Acme Robotics' $null ' TODO synergy' 'del' } -Warn 'W6'
Add-Case 'warn-verbs' 'Resume' @() { Edit-Paragraph $bullet '^Planned' 'Reduced' } -Warn 'W1'
Add-Case 'warn-watch' 'CoverLetter' @() { Add-Text 'At Acme Robotics' ' I am a menu guru.' } -Warn 'W2'
Add-Case 'watch-exempt' 'CoverLetter' @() { Add-Text 'At Acme Robotics' ' I won the Acme Guru Award.' }
Add-Case 'warn-month' 'Resume' @() { Edit-Paragraph 'Example Bakery' '2012' 'June 2012' } -Warn 'W3'
Add-Case 'warn-number' 'CoverLetter' @() { Add-Text 'At Acme Robotics' ' I led three teams.' } -Warn 'W4'
Add-Case 'warn-british' 'CoverLetter' @() { Add-Text 'At Acme Robotics' ' I organised it.' } -Warn 'W5'
Add-Case 'warn-highlight' 'CoverLetter' @() { Add-Run 'At Acme Robotics' (New-W 'highlight' @{ val = 'yellow' }) ' Look.' } -Warn 'W6'
Add-Case 'warn-comment' 'CoverLetter' @() { Add-Comment 'At Acme Robotics' } -Warn 'W6'
Add-Case 'warn-company' 'CoverLetter' @() $null 'Sample_Alex_CoverLetter_Nowhere_Role.docx' -Warn 'W7'
# An emptied list must turn its check off, not flag every line.
Add-Case 'empty-lists-r' 'Resume' @() { Edit-Paragraph 'Example Bakery' '2012' 'June 2012'; Add-Text $bullet ' TODO synergy guru organised three' } -RulesName 'empty'
Add-Case 'empty-lists-c' 'CoverLetter' @() { Add-Text 'At Acme Robotics' ' TODO synergy guru organised three' } -RulesName 'empty'
# A blank entry ('') must be ignored. With nothing else in the list, the check is off.
Add-Case 'blank-only' 'Resume' @() { Edit-Paragraph 'Example Bakery' '2012' 'June 2012'; Add-Text $bullet ' TODO synergy guru organised three' } -RulesName 'blank-only'
Add-Case 'blank-mixed' 'CoverLetter' @('8', '9') { Add-Text 'At Acme Robotics' ' TODO synergy guru organised three' } -RulesName 'blank-mixed' -Warn 'W2', 'W4', 'W5'

# ---------------------------------------------------------------------------
# Setup
# ---------------------------------------------------------------------------

$clock = [Diagnostics.Stopwatch]::StartNew()
$wordBefore = Get-WordIds
$realSendTo = Join-Path $env:APPDATA 'Microsoft\Windows\SendTo'
$sendToBefore = @(Get-Fingerprint $realSendTo)
$realData = Join-Path $env:LOCALAPPDATA 'document-preflight'
$realDataBefore = Test-Path -LiteralPath $realData
[void][IO.Directory]::CreateDirectory($Files)

# A copy of the scripts that asks for a Word that doesn't exist.
$brokenWord = Join-Path $Data 'no word'
Copy-Scripts $brokenWord
$m = Join-Path $brokenWord 'Measure-Pages.ps1'
[IO.File]::WriteAllText($m, (Edit-Text ([IO.File]::ReadAllText($m)) 'ComObject Word\.Application' 'ComObject NoSuchWord.Application'))
$Tool = if ($useWord) { $Root } else { $brokenWord }

# Changed copies of the example rules.
$exampleText = [IO.File]::ReadAllText($Example)
$empty = $exampleText
foreach ($k in 'BannedText', 'Placeholders', 'WatchText', 'NumberWords', 'BritishSpellings') { $empty = Edit-Text $empty "(?ms)^    $k = @\(.*?^    \)" "    $k = @()" }
$blank = $mixed = $wrongWord = $wrongKey = $wrongNumber = $exampleText
foreach ($k in 'BannedText', 'Placeholders', 'WatchText') {
    $blank = Edit-Text $blank "(?ms)^    $k = @\(.*?^    \)" "    $k = @(@{ Name = 'Blank'; Pattern = '' })"
    $mixed = Edit-Text $mixed "(?m)^    $k = @\(" "    $k = @(`n        @{ Name = 'Blank'; Pattern = '' }"
    $wrongWord = Edit-Text $wrongWord "(?m)^    $k = @\(" "    $k = @(`n        'guru'"
    $wrongKey = Edit-Text $wrongKey "(?m)^    $k = @\(" "    $k = @(`n        @{ Name = 'Wrong key'; Patern = 'guru' }"
    $wrongNumber = Edit-Text $wrongNumber "(?m)^    $k = @\(" "    $k = @(`n        @{ Name = 'Wrong number'; Pattern = 0 }"
}
foreach ($k in 'NumberWords', 'BritishSpellings') {
    $blank = Edit-Text $blank "(?ms)^    $k = @\(.*?^    \)" "    $k = @('')"
    $mixed = Edit-Text $mixed "(?m)^    $k = @\(" "    $k = @(`n        ''"
}
$variants = @{
    'no-bold' = Edit-Text $exampleText 'AllowBold = \$true' 'AllowBold = $$false'
    'empty'   = Edit-Text $empty "(?m)^    MonthPattern = '.*'" "    MonthPattern = ''"
    'blank-only'  = Edit-Text $blank "(?m)^    MonthPattern = '.*'" "    MonthPattern = ''"
    'blank-mixed' = $mixed
    'wrong-word'  = $wrongWord
    'wrong-key'   = $wrongKey
    'wrong-number' = $wrongNumber
    'typo-1'  = Edit-Text $exampleText 'MaxPages = 2' 'MaxPages = = 2'
    'typo-2'  = Edit-Text $exampleText "RuleLineColor = 'BFBFBF'" 'RuleLineColor = BFBFBF'
    'typo-3'  = Edit-Text $exampleText "RuleLineColor = 'BFBFBF'" "RuleLineColor = 'BFBFBF"
    'typo-4'  = Edit-Text $exampleText "'VOLUNTEER WORK'" "'VOLUNTEER'S WORK'"
    'typo-5'  = Edit-Text $exampleText "'SKILLS'\s+\)" "'SKILLS'"
    'short'   = Edit-Text $exampleText 'WordTimeoutSeconds = \d+' 'WordTimeoutSeconds = 6'
    'heading' = Edit-Text $exampleText "'VOLUNTEER WORK'" "'AWARDS'"
    'missing' = Edit-Text $exampleText "(?m)^    HeaderLineNumber = 2" ''
    'list-setting' = Edit-Text $exampleText "(?m)^    MonthPattern = ('.*')" "    MonthPattern = @(`$1, 'Spring')"
    'list-entry'   = Edit-Text $exampleText "Pattern = '\\bgurus\?\\b'" "Pattern = @('\bguru\b', '\bninja\b')"
    'type-pattern' = Edit-Text $exampleText "(Type = 'ThankYou';\s+)Pattern" '$1Patern'
    'type-name'    = Edit-Text $exampleText "Type = 'Resume';" "Typ = 'Resume';"
    'type-hint'    = Edit-Text $exampleText "Type = 'Resume';" "Type = 'Resme';"
    'type-master'  = Edit-Text $exampleText "Resume      = 'Alex" "Resme       = 'Alex"
    'no-names'     = Edit-Text $exampleText "(?m)^    FileNamePattern    = '.*'" "    FileNamePattern    = ''"
    'no-label'     = Edit-Text $exampleText '\(\?<type>' '('
    'no-dated'     = Edit-Text $exampleText "(?m)^    DatedLinePattern = '.*'" "    DatedLinePattern = ''"
    'own-type'     = Edit-Text (Edit-Text $exampleText '\|ThankYou\)' '|ThankYou|Portfolio)') "(?m)^    TypeHints = @\(" "    TypeHints = @(`n        @{ Type = 'Portfolio'; Pattern = 'Portfolio' }"
}
$ruleFiles = @{ example = $Example }
foreach ($k in $variants.Keys) { $ruleFiles[$k] = Join-Path $Data "$k.psd1"; [IO.File]::WriteAllText($ruleFiles[$k], $variants[$k]) }

foreach ($c in $cases) { New-Document $c.Kind $c.Path $c.Change }
$print = @(Get-Fingerprint $Files)
$ready = @($cases | Where-Object { $useWord -or -not $_.NeedsWord })
$letter = ($cases | Where-Object { $_.Id -eq 'clean-letter' }).Path

try {
    # -----------------------------------------------------------------------
    'One fault per document'
    # -----------------------------------------------------------------------
    # Several groups at once. Partners are found by folder, so splitting is safe.
    $groups = @{}
    $i = 0
    foreach ($c in $ready) {
        $label = if ($c.RulesName -eq 'example') { "group$($i++ % 3)" } else { "rules-$($c.RulesName)" }
        if (-not $groups.ContainsKey($label)) { $groups[$label] = [pscustomobject]@{ Paths = @(); RulesFile = $ruleFiles[$c.RulesName] } }
        $groups[$label].Paths += $c.Path
    }
    $runs = @(foreach ($k in $groups.Keys) { Start-Tool $k $groups[$k].Paths $groups[$k].RulesFile })
    $got = @{}
    foreach ($run in $runs) { foreach ($r in @(Wait-Tool $run)) { $got[$r.Name] = $r } }

    foreach ($c in $cases) {
        if ($ready -notcontains $c) { Skip $c.Id; continue }
        $r = $got[$c.Name]
        if (-not $r) { Assert $false $c.Id 'no result'; continue }
        $fail = @($r.Checks | Where-Object { $_.Status -eq 'fail' } | ForEach-Object { $_.Id } | Sort-Object)
        $warn = @($r.Checks | Where-Object { $_.Status -eq 'warn' -and ($_.Id -ne 'W7' -or $c.Warn -contains 'W7' -or $c.Id -eq 'clean-letter') } | ForEach-Object { $_.Id } | Sort-Object)
        # Without Word, a resume that has no failures must not be called a pass.
        $status = if ($c.Fail.Count) { 'fail' } elseif (-not $useWord -and $r.Type -eq 'Resume') { 'notchecked' } else { 'pass' }
        $pages = if ($useWord) { $c.Pages } else { 0 }
        $ok = ($fail -join ',') -eq ($c.Fail -join ',') -and ($warn -join ',') -eq ($c.Warn -join ',') -and $r.Status -eq $status -and $r.Pages -eq $pages -and
            (-not $c.Note -or ($r.Notes -join ' ') -match $c.Note)
        $why = @($r.Checks | Where-Object { $_.Status -eq 'fail' } | ForEach-Object { $_.Findings | ForEach-Object { $_.Message } } | Select-Object -Unique) -join ' / '
        Assert $ok "$($c.Id): fails [$($fail -join ',')] warns [$($warn -join ',')] pages $($r.Pages)" "expected $status, fails [$($c.Fail -join ',')] warns [$($c.Warn -join ',')] pages $pages; got $($r.Status); notes: $($r.Notes -join ' '); $why"
    }

    # -----------------------------------------------------------------------
    'What the report points to'
    # -----------------------------------------------------------------------
    function Get-Finding([string]$Id, [string]$Check) {
        $name = ($cases | Where-Object { $_.Id -eq $Id }).Name
        return @(($got[$name].Checks | Where-Object { $_.Id -eq $Check }).Findings)[0]
    }
    if ($useWord) {
        $f = Get-Finding 'block-split' '2'
        Assert ($f.Page -eq 2 -and $f.Text.StartsWith('Tracked supplies') -and $f.Message -match '^Example Bakery runs from page 1 to page 2') 'a split block: the right employer, page, and line' ($f | ConvertTo-Json)
        $f = Get-Finding 'subrole-split' '2'
        Assert ($f.Message -match '^Acme Robotics runs from page 1 to page 2') 'a sub-role belongs to its employer' ($f | ConvertTo-Json)
        $f = Get-Finding 'heading-alone' '2'
        Assert ($f.Page -eq 1 -and $f.Message -match 'EDUCATION heading is on page 1') 'a heading left behind' ($f | ConvertTo-Json)
    } else { Skip 'a split block'; Skip 'a sub-role'; Skip 'a heading left behind' }
    Assert ($got['Sample_Alex_CoverLetter_Example-Foods_Kitchen-Manager.docx'].Last -eq $closing) 'the last paragraph of a cover letter' ''

    # -----------------------------------------------------------------------
    'Rules that are emptied or left blank'
    # -----------------------------------------------------------------------
    foreach ($id in 'empty-lists-r', 'blank-only') {
        $checks = $got[($cases | Where-Object { $_.Id -eq $id }).Name].Checks
        $state = @($checks | Where-Object { $_.Id -in '8', '9', 'W2', 'W3', 'W4', 'W5' } | ForEach-Object { "$($_.Id)=$($_.Status)" }) -join ', '
        Assert ($state -eq '8=na, 9=na, W2=na, W3=na, W4=na, W5=na') "${id}: all six checks are off ($state)" ''
    }
    $checks = $got[($cases | Where-Object { $_.Id -eq 'blank-mixed' }).Name].Checks
    $state = @($checks | Where-Object { $_.Id -in '8', '9', 'W2', 'W4', 'W5' } | ForEach-Object { "$($_.Id)=$(@($_.Findings).Count)" }) -join ', '
    Assert ($state -eq '8=1, 9=1, W2=1, W4=1, W5=1') "blank-mixed: only the real words are found, once each ($state)" ''
    # A mistyped entry next to correct ones. If it were skipped, a word you listed would go unchecked
    # and the report would call it a pass. The resume has no faults, so any finding is the mistake showing.
    # PowerShell can take an unquoted 0 for a blank. The resume has zeros in it, so that one shows too.
    $wrong = [ordered]@{ 'wrong-word' = 'a plain word in place of an entry'; 'wrong-key' = 'an entry with "Pattern" misspelled'; 'wrong-number' = 'an unquoted 0 as the pattern' }
    $wrongRuns = @(foreach ($k in $wrong.Keys) { Start-Tool $k @($cases[0].Path) $ruleFiles[$k] $brokenWord })
    $i = 0
    foreach ($k in $wrong.Keys) {
        $o = @(Wait-Tool $wrongRuns[$i++])
        $state = @($o[0].Checks | Where-Object { $_.Id -in '8', '9', 'W2' } | ForEach-Object { "$($_.Id)=$($_.Status)" }) -join ', '
        Assert ($state -eq '8=fail, 9=fail, W2=warn') "$($wrong[$k]): the mistake shows in the report ($state)" ''
    }

    # -----------------------------------------------------------------------
    'Copy for Claude'
    # -----------------------------------------------------------------------
    function Get-CopyText([string]$Label) {
        $h = Get-Report $Label
        $m = [regex]::Match($h, '(?s)<textarea id=text[^>]*>(.*?)</textarea>')
        return [pscustomobject]@{ Button = $h -match '<button id=copy'; Text = [Net.WebUtility]::HtmlDecode($m.Groups[1].Value) }
    }
    $texts = @{}
    foreach ($k in $groups.Keys) { $texts[$k] = (Get-CopyText $k).Text }
    $text = $texts.Values -join "`n"
    $lost = @(foreach ($c in $ready) {
        $found = @($got[$c.Name].Checks | Where-Object { $_.Status -in 'fail', 'warn' })
        if ($found.Count -and -not $text.Contains("File: $($c.Path)")) { "$($c.Id): path" }
        foreach ($k in $found) { foreach ($f in $k.Findings) { if (-not $text.Contains($f.Message)) { "$($c.Id): $($f.Message)" } } }
    })
    Assert (-not $lost.Count) 'every faulty file and every kind of finding is in the copied text' ($lost -join '; ')
    $intro = (Import-PowerShellDataFile -LiteralPath $Example).CopyForClaude
    Assert ($intro -and $texts['group0'].StartsWith($intro)) 'it starts with the instructions from the rules file' ''
    Assert ($text.Contains('flagged: synergy (3 times in this line)')) 'it says when a problem appears more than once in a line' ''

    # -----------------------------------------------------------------------
    'Files that cannot be checked'
    # -----------------------------------------------------------------------
    $odd = Join-Path $Data 'odd files'
    [void][IO.Directory]::CreateDirectory("$odd\A folder")
    [IO.File]::WriteAllText("$odd\notes.txt", 'x'); [IO.File]::WriteAllText("$odd\damaged.docx", 'not a zip')
    $s = @(Wait-Tool (Start-Tool 'skips' @("$odd\notes.txt", "$odd\A folder", "$odd\damaged.docx", "$odd\gone.docx")))
    Assert ($s.Count -eq 4 -and -not @($s | Where-Object { $_.Status -ne 'notchecked' }).Count) 'text file, folder, damaged file, and missing file are all "not checked"' (($s | ForEach-Object { "$($_.Name)=$($_.Status)" }) -join '; ')
    $none = Get-CopyText 'skips'
    Assert (-not $none.Button -and -not $none.Text) 'no copy button when there is nothing to fix' ''

    # -----------------------------------------------------------------------
    'Problems in the rules file'
    # -----------------------------------------------------------------------
    $typos = [ordered]@{ 'typo-1' = 'MaxPages = '; 'typo-2' = 'RuleLineColor = '; 'typo-3' = 'RuleLineColor = '; 'typo-4' = "'VOLUNTEER"; 'typo-5' = "'SKILLS'" }
    $typoRuns = @(foreach ($k in $typos.Keys) { Start-Tool $k @($letter) $ruleFiles[$k] })
    foreach ($run in $typoRuns) { [void](Wait-Tool $run) }
    foreach ($k in $typos.Keys) {
        $at = ($variants[$k].Substring(0, $variants[$k].IndexOf($typos[$k])) -split "`n").Count
        $m = [regex]::Match((Get-Report $k), 'problem in rules\.psd1\. Line (\d+), or a few lines above it, has a typo')
        $said = [int]('0' + $m.Groups[1].Value)
        Assert ($said -ge $at -and $said -le $at + 8) "${k}: the typo is on line $at, and the report says line $said" ''
    }
    [void](Wait-Tool (Start-Tool 'missing' @($cases[0].Path) $ruleFiles['missing']))
    Assert ((Get-Report 'missing') -match 'rules\.psd1 is missing: HeaderLineNumber') 'a missing setting: the report names it' ''
    # These would otherwise pass unseen: a list matches nothing, a file type with no pattern matches
    # every name, and a resume with the wrong type skips its layout checks.
    $guards = [ordered]@{
        'list-setting' = @('a list in place of a pattern', 'has a list where one pattern belongs, in MonthPattern\.')
        'list-entry'   = @("a list as an entry's pattern", 'has a list where one pattern belongs, in WatchText\.')
        'type-pattern' = @('a file type with "Pattern" misspelled', 'has an entry without a Type or a Pattern, in TypeHints\.')
        'type-name'    = @('a file type with "Type" misspelled', 'has an entry without a Type or a Pattern, in TypeHints\.')
        'type-hint'    = @('a misspelled type in TypeHints', 'has a file type that isn&#39;t in FileNamePattern: Resme\.')
        'type-master'  = @('a misspelled type in Masters', 'has a file type that isn&#39;t in FileNamePattern: Resme\.')
        'no-names'     = @('an empty file name rule', 'has no type label in FileNamePattern\.')
        'no-label'     = @('a file name rule without its type label', 'has no type label in FileNamePattern\.')
        'no-dated'     = @('an empty dated line rule', 'has an empty DatedLinePattern\.')
    }
    $guardRuns = @(foreach ($k in @($guards.Keys) + 'own-type') { Start-Tool $k @($letter) $ruleFiles[$k] $brokenWord })
    $o = @(foreach ($run in $guardRuns) { Wait-Tool $run })
    foreach ($k in $guards.Keys) { Assert ((Get-Report $k) -match "problem in rules\.psd1\. rules\.psd1 $($guards[$k][1])") "$($guards[$k][0]): the report names the setting" '' }
    Assert ((Get-Report 'own-type') -notmatch 'problem in rules\.psd1' -and $o[-1].Type -eq 'CoverLetter') 'a file type of your own is accepted' ''
    # A script's line number would send you to the wrong file.
    $scriptLine = '\(line \d+ of [^)]*\)'
    $extra = @(foreach ($k in @($typos.Keys) + 'missing' + @($guards.Keys)) { if ((Get-Report $k) -match $scriptLine) { "${k}: $($Matches[0])" } })
    Assert (-not $extra.Count) "every problem in the rules file: the report doesn't name a script line" ($extra -join '; ')
    $faulty = Join-Path $Data 'faulty script'
    Copy-Scripts $faulty
    [IO.File]::AppendAllText((Join-Path $faulty 'Preflight.Checks.ps1'), "`nthrow 'Planted fault.'`n")
    [void](Wait-Tool (Start-Tool 'faulty' @($letter) $Example $faulty))
    Assert ((Get-Report 'faulty') -match 'Planted fault\. \(line \d+ of Preflight\.Checks\.ps1\)') 'a fault in a script: the report still names the script line' ''
    if ($useWord) {
        $o = @(Wait-Tool (Start-Tool 'heading' @($cases[0].Path) $ruleFiles['heading']))
        $c = @($o[0].Checks | Where-Object { $_.Id -eq '2' })[0]
        Assert ($o[0].Status -eq 'notchecked' -and $c.Status -eq 'notchecked' -and $c.Note -match 'heading not found: AWARDS') "a heading that isn't in the resume: incomplete, and the report names it" ($o | ConvertTo-Json -Depth 4)
    } else { Skip "a heading that isn't in the resume" }

    # -----------------------------------------------------------------------
    'A document that is open elsewhere'
    # -----------------------------------------------------------------------
    $hold = [IO.File]::Open($letter, 'Open', 'ReadWrite', 'Read')
    try { $o = @(Wait-Tool (Start-Tool 'open' @($letter))) } finally { $hold.Dispose() }
    Assert ($o.Count -eq 1 -and $o[0].Status -eq 'pass' -and ($o[0].Notes -join ' ') -match 'unsaved edits') 'checked, with a warning about unsaved edits' ($o | ConvertTo-Json -Depth 3)

    # -----------------------------------------------------------------------
    'Word cannot start'
    # -----------------------------------------------------------------------
    $o = @(Wait-Tool (Start-Tool 'no-word' @($cases[0].Path) $Example $brokenWord))
    Assert ($o.Count -eq 1 -and $o[0].Status -eq 'notchecked' -and ($o[0].Notes -join ' ') -match 'Page numbers are unavailable') 'the resume is incomplete, not a pass' ($o | ConvertTo-Json -Depth 3)

    # -----------------------------------------------------------------------
    'Word stops responding'
    # -----------------------------------------------------------------------
    if ($useWord) {
        Add-Type -Namespace T -Name Nt -MemberDefinition '[DllImport("ntdll.dll")] public static extern int NtSuspendProcess(IntPtr h);'
        $h = Start-Tool 'hang' @($cases | Where-Object { $_.Kind -eq 'Resume' } | Select-Object -First 12 | ForEach-Object { $_.Path }) $ruleFiles['short']
        $id = 0
        while (-not $id -and -not $h.Process.HasExited) {
            $f = Get-ChildItem -LiteralPath $h.Dir -Filter 'word.json' -Recurse -ErrorAction SilentlyContinue | Select-Object -First 1
            if ($f) { try { $id = ([IO.File]::ReadAllText($f.FullName) | ConvertFrom-Json).Id } catch { } } else { Start-Sleep -Milliseconds 20 }
        }
        # Freeze only the hidden Word that the tool just started.
        $frozen = if ($id -and $wordBefore -notcontains $id) { Get-Process -Id $id -ErrorAction SilentlyContinue }
        if ($frozen) { [void][T.Nt]::NtSuspendProcess($frozen.Handle) }
        $r = @(Wait-Tool $h 60)
        $stuck = @($r | Where-Object { ($_.Notes -join ' ') -match "didn't respond" })
        Assert ($stuck.Count -gt 0 -and -not @($stuck | Where-Object { $_.Status -eq 'pass' }).Count) "reported on $($stuck.Count) of $($r.Count) files, none called a pass" (($r | ForEach-Object { "$($_.Status): $($_.Notes)" }) -join '; ')
        Assert ($frozen -and $frozen.WaitForExit(5000)) 'the stuck Word was closed' ''
        if ($frozen -and -not $frozen.HasExited) { $frozen.Kill() }
    } else { Skip 'a frozen Word is reported'; Skip 'a frozen Word is closed' }

    # -----------------------------------------------------------------------
    'Install, run from the shortcut, and uninstall (in the temporary folder)'
    # -----------------------------------------------------------------------
    $mine = Join-Path $Data 'my tools'
    Copy-Scripts $mine
    if (-not $useWord) { Copy-Item -LiteralPath (Join-Path $brokenWord 'Measure-Pages.ps1') -Destination $mine -Force }
    $sendTo = Join-Path $Data 'Send To'
    [void][IO.Directory]::CreateDirectory($sendTo)
    $link = Join-Path $sendTo 'Preflight Check.lnk'
    $shell = New-Object -ComObject WScript.Shell
    function Invoke-Script([string]$Name, [string[]]$More) {
        $out = & $PowerShell -NoProfile -ExecutionPolicy Bypass -File (Join-Path $mine $Name) -SendTo $sendTo -Quiet @More
        return [pscustomobject]@{ Code = $LASTEXITCODE; Text = ($out -join ' ') }
    }
    function Start-FromShortcut([string]$Label) {
        $s = $shell.CreateShortcut($link)
        $p = Start-Process $s.TargetPath -ArgumentList "$($s.Arguments) -NoOpen -DataDir `"$Data\$Label`" -ResultFile `"$Data\$Label.json`" `"$letter`"" -WindowStyle Hidden -PassThru
        [void]$p.Handle
        return @(Wait-Tool ([pscustomobject]@{ Process = $p; Out = "$Data\$Label.json" }))
    }
    $x = Invoke-Script 'install.ps1'
    Assert ($x.Code -eq 0 -and (Test-Path -LiteralPath $link) -and $shell.CreateShortcut($link).Arguments.Contains("`"$mine\Start-Preflight.ps1`"")) 'install makes a shortcut to this copy' $x.Text
    $x = Invoke-Script 'install.ps1'
    Assert ($x.Code -eq 0 -and @(Get-ChildItem -LiteralPath $sendTo).Count -eq 1) 'installing again is safe' $x.Text
    [void](Start-FromShortcut 'shortcut-1')
    $h = Get-Report 'shortcut-1'
    Assert ($h -match 'Copy rules\.example\.psd1') 'without rules.psd1, the report says how to make one' ''
    Assert ($h -and $h -notmatch $scriptLine) "without rules.psd1, the report doesn't name a script line" "$([regex]::Match($h, $scriptLine))"
    Copy-Item -LiteralPath $Example -Destination (Join-Path $mine 'rules.psd1')
    $o = @(Start-FromShortcut 'shortcut-2')
    Assert ($o.Count -eq 1 -and $o[0].Status -eq 'pass') 'with a copy of the example, the shortcut checks a document' ($o | ConvertTo-Json -Depth 3)

    $appData = Join-Path $Data 'app data\document-preflight'
    $other = Join-Path $Data 'app data\something-else'
    foreach ($d in $appData, $other) { [void][IO.Directory]::CreateDirectory($d); [IO.File]::WriteAllText("$d\x.html", 'x') }
    $x = Invoke-Script 'uninstall.ps1' @('-DataDir', $other)
    Assert ($x.Code -eq 0 -and -not (Test-Path -LiteralPath $link) -and (Test-Path -LiteralPath "$other\x.html")) 'uninstall removes the shortcut, but not a folder with another name' $x.Text
    $x = Invoke-Script 'uninstall.ps1' @('-DataDir', $appData)
    Assert ($x.Code -eq 0 -and -not (Test-Path -LiteralPath $appData)) 'uninstall removes the saved reports' $x.Text
    $s = $shell.CreateShortcut($link); $s.TargetPath = Join-Path $env:SystemRoot 'System32\notepad.exe'; $s.Save()
    $before = @(Get-Fingerprint $sendTo)
    $x = Invoke-Script 'install.ps1'; $y = Invoke-Script 'uninstall.ps1' @('-DataDir', $appData)
    Assert ($x.Code -eq 1 -and $y.Code -eq 0 -and -not (Compare-Object $before @(Get-Fingerprint $sendTo))) "someone else's shortcut with the same name is left alone" "$($x.Text) $($y.Text)"

    # -----------------------------------------------------------------------
    'Cleanup'
    # -----------------------------------------------------------------------
    if ($useWord) {
        for ($i = 0; $i -lt 20 -and @(Get-WordIds | Where-Object { $wordBefore -notcontains $_ }).Count; $i++) { Start-Sleep -Milliseconds 500 }
        Assert (-not @(Get-WordIds | Where-Object { $wordBefore -notcontains $_ }).Count) 'no hidden Word left running' ''
        Assert (-not @($wordBefore | Where-Object { (Get-WordIds) -notcontains $_ }).Count) "Word windows open before the test are still open ($($wordBefore.Count))" ''
    } else { Skip 'no hidden Word left running'; Skip 'open Word windows stay open' }
    Assert (-not @(Get-ChildItem -LiteralPath $Data -Directory -Recurse -Filter 'work' | Get-ChildItem).Count) 'temporary copies were deleted' ''
    Assert ($print.Count -eq $cases.Count -and -not (Compare-Object $print @(Get-Fingerprint $Files))) "the documents are unchanged ($($print.Count) files)" ''
    Assert (-not (Compare-Object $sendToBefore @(Get-Fingerprint $realSendTo)) -and (Test-Path -LiteralPath $realData) -eq $realDataBefore) 'your real Send To menu and saved reports were not touched' ''
} finally {
    if ($Keep) { "Kept: $Data" } else { Remove-Item -LiteralPath $Data -Recurse -Force -ErrorAction SilentlyContinue }
}
''
"$script:good passed, $script:bad wrong, $script:skipped skipped, in $([int]$clock.Elapsed.TotalSeconds) seconds"
if ($script:bad) { exit 1 }
