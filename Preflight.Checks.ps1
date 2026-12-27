# Reads .docx files and runs every check. Dot-sourced by Start-Preflight.ps1.
# Rules come from rules.psd1; nothing here should restate one.
# Works in memory only: it never writes to disk and never opens Word.
# Keep this file plain ASCII. Windows PowerShell 5.1 misreads other characters.

Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.Drawing

$script:W  = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
$script:A  = 'http://schemas.openxmlformats.org/drawingml/2006/main'
$script:MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006'

# ---------------------------------------------------------------------------
# Rules file
# ---------------------------------------------------------------------------

# The line where a typo shows up, or nothing. PowerShell's own message doesn't give it.
function Find-Typo([string]$Path) {
    $errors = $null
    $tree = [Management.Automation.Language.Parser]::ParseFile($Path, [ref]$null, [ref]$errors)
    # A word without quotes reads as a command, and a rules file can't hold commands or variables.
    $stray = $tree.Find({ param($n) $n -is [Management.Automation.Language.CommandAst] -or
        ($n -is [Management.Automation.Language.VariableExpressionAst] -and $n.VariablePath.UserPath -notin 'true', 'false', 'null') }, $true)
    return @(@($errors) + @($stray) | Where-Object { $_ } | ForEach-Object { $_.Extent.StartLineNumber } | Sort-Object)[0]
}

function Import-Rules([string]$Path) {
    $typo = Find-Typo $Path
    if ($typo) { throw "Line $typo, or a few lines above it, has a typo. Look for a missing quote, comma, or bracket." }
    $rules = Import-PowerShellDataFile -LiteralPath $Path -ErrorAction Stop
    $required = 'Masters', 'FileNamePattern', 'FileNameConvention', 'TypeHints', 'MaxPages', 'EmployerSections',
        'SingleBlockSections', 'EmployersWithSubRoles', 'DatedLinePattern', 'LastBulletSpaceAfter',
        'OtherBulletSpaceAfter', 'RuleLineColor', 'AllowedFonts', 'AllowBold', 'HeaderLineNumber', 'BannedText', 'Placeholders',
        'NotVerbs', 'WatchText', 'MonthPattern', 'NumberWords', 'BritishSpellings',
        'CompanyAliases', 'SignOffPattern', 'WordTimeoutSeconds', 'KeepReports'
    $missing = @($required | Where-Object { -not $rules.ContainsKey($_) })
    if ($missing.Count) { throw "rules.psd1 is missing: $($missing -join ', ')" }
    # PowerShell joins a list into one long pattern that matches nothing, so a word check would always pass.
    $lists = @('FileNamePattern', 'DatedLinePattern', 'MonthPattern', 'SignOffPattern' | Where-Object { $rules[$_] -is [Collections.ICollection] })
    foreach ($k in 'TypeHints', 'BannedText', 'Placeholders', 'WatchText') {
        foreach ($r in $rules[$k]) { if ($r.Pattern -is [Collections.ICollection]) { $lists += $k; break } }
    }
    if ($lists.Count) { throw "rules.psd1 has a list where one pattern belongs, in $($lists -join ', ')." }
    # A file type with no pattern would match every name.
    foreach ($h in $rules.TypeHints) {
        if (-not $h.Type -or -not $h.Pattern) { throw 'rules.psd1 has an entry without a Type or a Pattern, in TypeHints.' }
    }
    # A resume with the wrong type, or none, would skip its layout checks and could pass.
    if ($rules.FileNamePattern -notmatch '\(\?<type>') { throw 'rules.psd1 has no type label in FileNamePattern. The tool needs it to tell what each file is.' }
    # An empty one would match every line, so a split job could pass the page-break check.
    if (-not $rules.DatedLinePattern) { throw 'rules.psd1 has an empty DatedLinePattern. The tool needs it to tell where each job starts.' }
    # The types are your own, so a misspelled one can be caught only when FileNamePattern lists them.
    $types = [regex]::Match($rules.FileNamePattern, '\(\?<type>([\w|-]+)\)').Groups[1].Value
    if ($types) {
        $odd = @(@($rules.Masters.Keys) + @($rules.TypeHints | ForEach-Object { $_.Type }) | Where-Object { $_ -and $_ -notin $types.Split('|') } | Select-Object -Unique)
        if ($odd.Count) { throw "rules.psd1 has a file type that isn't in FileNamePattern: $($odd -join ', ')." }
    }
    $patterns = @($rules.FileNamePattern, $rules.DatedLinePattern, $rules.MonthPattern, $rules.SignOffPattern)
    $patterns += @($rules.TypeHints | ForEach-Object { $_.Pattern })
    $patterns += @($rules.BannedText | ForEach-Object { $_.Pattern })
    $patterns += @($rules.Placeholders | ForEach-Object { $_.Pattern })
    $patterns += @($rules.WatchText | ForEach-Object { $_.Pattern })
    $patterns += @($rules.BritishSpellings)
    foreach ($p in $patterns) {
        try { [void][regex]::new($p) } catch { throw "rules.psd1 has a pattern that isn't valid: $p" }
    }
    return $rules
}

# ---------------------------------------------------------------------------
# Reading a document
# ---------------------------------------------------------------------------

# Reads the saved bytes without blocking Word or the sync client, and reports
# whether another program has the file open for writing.
function Read-FileBytes([string]$Path) {
    $inUse = $false
    try {
        $probe = [IO.File]::Open($Path, 'Open', 'Read', 'Read')
        $probe.Dispose()
    } catch [IO.IOException] { $inUse = $true }
    $fs = [IO.File]::Open($Path, 'Open', 'Read', 'ReadWrite, Delete')
    try {
        $ms = New-Object IO.MemoryStream
        $fs.CopyTo($ms)
        return [pscustomobject]@{ Bytes = $ms.ToArray(); InUse = $inUse }
    } finally { $fs.Dispose() }
}

function Get-WAttr($Node, [string]$Name) {
    if ($null -eq $Node) { return $null }
    $a = $Node.Attributes.GetNamedItem($Name, $script:W)
    if ($null -eq $a) { return $null }
    return $a.Value
}

function Get-WChild($Node, [string]$Name) {
    if ($null -eq $Node) { return $null }
    foreach ($c in $Node.ChildNodes) {
        if ($c.LocalName -eq $Name -and $c.NamespaceURI -eq $script:W) { return $c }
    }
    return $null
}

function Test-WOn($Node) {
    if ($null -eq $Node) { return $false }
    $v = Get-WAttr $Node 'val'
    return ($v -notin '0', 'false', 'off', 'none')
}

function Read-Docx([byte[]]$Bytes) {
    $zip = New-Object IO.Compression.ZipArchive((New-Object IO.MemoryStream(, $Bytes)))
    $parts = @{}
    try {
        foreach ($e in $zip.Entries) {
            if ($e.FullName -notmatch '^word/(document|styles|fontTable|comments|footnotes|endnotes|header\d*|footer\d*|theme/theme\d*)\.xml$') { continue }
            $x = New-Object Xml.XmlDocument
            $x.XmlResolver = $null
            $x.PreserveWhitespace = $true
            $s = $e.Open()
            try { $x.Load($s) } finally { $s.Dispose() }
            $parts[$e.FullName] = $x
        }
    } finally { $zip.Dispose() }
    if (-not $parts.ContainsKey('word/document.xml')) { throw 'This is not a Word document, or it is damaged.' }

    $doc = [pscustomobject]@{
        Parts = $parts; Styles = @{}; DefaultStyle = $null; DocDefaultR = $null; DocDefaultP = $null
        Theme = @{ major = $null; minor = $null }; Embedded = @(); Paras = @(); Body = @(); Chains = @{}
    }

    if ($parts.ContainsKey('word/styles.xml')) {
        foreach ($n in $parts['word/styles.xml'].DocumentElement.ChildNodes) {
            if ($n.LocalName -eq 'docDefaults') {
                $doc.DocDefaultR = Get-WChild (Get-WChild $n 'rPrDefault') 'rPr'
                $doc.DocDefaultP = Get-WChild (Get-WChild $n 'pPrDefault') 'pPr'
            } elseif ($n.LocalName -eq 'style') {
                $id = Get-WAttr $n 'styleId'
                $doc.Styles[$id] = @{
                    BasedOn = Get-WAttr (Get-WChild $n 'basedOn') 'val'
                    PPr = Get-WChild $n 'pPr'; RPr = Get-WChild $n 'rPr'
                }
                if ((Get-WAttr $n 'type') -eq 'paragraph' -and (Get-WAttr $n 'default') -in '1', 'true') { $doc.DefaultStyle = $id }
            }
        }
    }

    $themeName = $parts.Keys | Where-Object { $_ -like 'word/theme/*' } | Sort-Object | Select-Object -First 1
    if ($themeName) {
        $ns = New-Object Xml.XmlNamespaceManager($parts[$themeName].NameTable)
        $ns.AddNamespace('a', $script:A)
        foreach ($k in 'major', 'minor') {
            $l = $parts[$themeName].SelectSingleNode("//a:${k}Font/a:latin", $ns)
            if ($l) { $doc.Theme[$k] = $l.GetAttribute('typeface') }
        }
    }

    if ($parts.ContainsKey('word/fontTable.xml')) {
        $doc.Embedded = @($parts['word/fontTable.xml'].DocumentElement.ChildNodes |
            Where-Object { $_.LocalName -eq 'font' -and (Get-WChild $_ 'embedRegular') } | ForEach-Object { Get-WAttr $_ 'name' })
    }

    $list = New-Object Collections.ArrayList
    $order = @('word/document.xml') + @($parts.Keys | Where-Object { $_ -match '/(header|footer|footnotes|endnotes)' } | Sort-Object)
    foreach ($name in $order) {
        $x = $parts[$name]
        $ns = New-Object Xml.XmlNamespaceManager($x.NameTable)
        $ns.AddNamespace('w', $script:W); $ns.AddNamespace('mc', $script:MC)
        $where = if ($name -eq 'word/document.xml') { 'body' } else { [regex]::Match($name, '(header|footer|footnote|endnote)').Value }
        foreach ($p in $x.SelectNodes('//w:p[not(ancestor::mc:Fallback)]', $ns)) {
            $para = Read-Paragraph $doc $p
            $para.Index = $list.Count
            $para.Where = $where
            if ($where -eq 'body' -and $p.SelectSingleNode('ancestor::w:txbxContent', $ns)) { $para.Where = 'text box' }
            [void]$list.Add($para)
        }
    }
    $doc.Paras = $list.ToArray()
    $doc.Body = @($doc.Paras | Where-Object { $_.Where -eq 'body' })
    return $doc
}

# Style IDs from the given style down to the one it is ultimately based on.
function Get-StyleChain($Doc, [string]$Id) {
    if (-not $Id) { return @() }
    if ($Doc.Chains.ContainsKey($Id)) { return $Doc.Chains[$Id] }
    $chain = New-Object Collections.ArrayList
    $cur = $Id
    while ($cur -and $Doc.Styles.ContainsKey($cur) -and -not $chain.Contains($cur)) {
        [void]$chain.Add($cur)
        $cur = $Doc.Styles[$cur].BasedOn
    }
    $Doc.Chains[$Id] = $chain.ToArray()
    return $Doc.Chains[$Id]
}

# The paragraph-property containers that apply, strongest first.
function Get-PPrLayers($Doc, $PPr, [string]$StyleId) {
    if ($PPr) { $PPr }
    foreach ($s in (Get-StyleChain $Doc $StyleId)) { if ($Doc.Styles[$s].PPr) { $Doc.Styles[$s].PPr } }
    if ($Doc.DocDefaultP) { $Doc.DocDefaultP }
}

function Read-Paragraph($Doc, $P) {
    $ppr = Get-WChild $P 'pPr'
    $style = Get-WAttr (Get-WChild $ppr 'pStyle') 'val'
    if (-not $style) { $style = $Doc.DefaultStyle }
    $layers = @(Get-PPrLayers $Doc $ppr $style)

    $num = $null; $after = $null; $auto = $null; $context = $null
    $edges = @{}; $ind = @{}
    foreach ($l in $layers) {
        if ($null -eq $num) { $num = Get-WAttr (Get-WChild (Get-WChild $l 'numPr') 'numId') 'val' }
        $sp = Get-WChild $l 'spacing'
        if ($sp) {
            if ($null -eq $after) { $after = Get-WAttr $sp 'after' }
            if ($null -eq $auto) { $auto = Get-WAttr $sp 'afterAutospacing' }
        }
        if ($null -eq $context) { $c = Get-WChild $l 'contextualSpacing'; if ($c) { $context = Test-WOn $c } }
        $b = Get-WChild $l 'pBdr'
        if ($b) {
            foreach ($e in $b.ChildNodes) {
                if ($e.NamespaceURI -eq $script:W -and -not $edges.ContainsKey($e.LocalName)) { $edges[$e.LocalName] = $e }
            }
        }
        $i = Get-WChild $l 'ind'
        if ($i) { foreach ($a in $i.Attributes) { if (-not $ind.ContainsKey($a.LocalName)) { $ind[$a.LocalName] = $a.Value } } }
    }
    $border = @{}
    foreach ($side in 'top', 'left', 'bottom', 'right', 'between') {
        $border[$side] = ''
        if ($edges.ContainsKey($side)) {
            $v = Get-WAttr $edges[$side] 'val'
            if ($v -notin 'nil', 'none') { $border[$side] = '{0}/{1}/{2}/{3}' -f $v, (Get-WAttr $edges[$side] 'sz'), (Get-WAttr $edges[$side] 'space'), (Get-WAttr $edges[$side] 'color') }
        }
    }

    $runs = New-Object Collections.ArrayList
    Add-Runs $P $runs
    return [pscustomobject]@{
        Index = 0; Where = ''; Node = $P; Style = $style
        Text = -join ($runs | ForEach-Object { $_.Text }); Runs = $runs.ToArray()
        IsBullet = ($num -and $num -ne '0')
        After = $(if ($after) { [int]$after } else { 0 }); AfterAuto = ($auto -in '1', 'true', 'on'); Contextual = [bool]$context
        Border = $border
        BorderKey = (('top', 'left', 'bottom', 'right', 'between' | ForEach-Object { $border[$_] }) -join '|') + '|' +
            (($ind.Keys | Sort-Object | ForEach-Object { "$_=$($ind[$_])" }) -join ',')
        StartPage = $null; EndPage = $null
    }
}

# Collects this paragraph's own runs. Skips deleted text and nested paragraphs
# (text boxes), which are read as paragraphs of their own.
function Add-Runs($Node, $Runs) {
    foreach ($c in $Node.ChildNodes) {
        if ($c.NodeType -ne 'Element') { continue }
        if ($c.NamespaceURI -eq $script:W) {
            if ($c.LocalName -in 'p', 'pPr', 'del', 'moveFrom') { continue }
            if ($c.LocalName -eq 'r') {
                $sb = New-Object Text.StringBuilder
                $sym = $null
                foreach ($t in $c.ChildNodes) {
                    if ($t.NamespaceURI -ne $script:W) { continue }
                    switch ($t.LocalName) {
                        't'             { [void]$sb.Append($t.InnerText) }
                        'tab'           { [void]$sb.Append("`t") }
                        'br'            { [void]$sb.Append("`n") }
                        'cr'            { [void]$sb.Append("`n") }
                        'noBreakHyphen' { [void]$sb.Append([char]0x2011) }
                        'sym'           { $sym = Get-WAttr $t 'font' }
                    }
                }
                if ($sb.Length -or $sym) { [void]$Runs.Add([pscustomobject]@{ Text = $sb.ToString(); RPr = (Get-WChild $c 'rPr'); Sym = $sym }) }
                continue
            }
        }
        if ($c.NamespaceURI -eq $script:MC -and $c.LocalName -eq 'Fallback') { continue }
        Add-Runs $c $Runs
    }
}

# The font Word is asked to use. Slot is 'ascii' for plain characters, 'hAnsi' for the rest.
function Get-RunFont($Doc, $Para, $Run, [string]$Slot) {
    $layers = New-Object Collections.ArrayList
    if ($Run.RPr) {
        [void]$layers.Add($Run.RPr)
        $rs = Get-WAttr (Get-WChild $Run.RPr 'rStyle') 'val'
        foreach ($s in (Get-StyleChain $Doc $rs)) { [void]$layers.Add($Doc.Styles[$s].RPr) }
    }
    foreach ($s in (Get-StyleChain $Doc $Para.Style)) { [void]$layers.Add($Doc.Styles[$s].RPr) }
    [void]$layers.Add($Doc.DocDefaultR)
    foreach ($l in $layers) {
        $f = Get-WChild $l 'rFonts'
        if (-not $f) { continue }
        $theme = Get-WAttr $f "${Slot}Theme"
        if ($theme) { if ($theme -like 'major*') { return $Doc.Theme.major } else { return $Doc.Theme.minor } }
        $name = Get-WAttr $f $Slot
        if ($name) { return $name }
    }
    return 'Times New Roman'
}

function Get-ParaFonts($Doc, $Para) {
    $fonts = @{}
    foreach ($r in $Para.Runs) {
        $used = @()
        if ($r.Text -match '[\x20-\x7E]') { $used += Get-RunFont $Doc $Para $r 'ascii' }
        if ($r.Text -match '[^\x00-\x7E]') { $used += Get-RunFont $Doc $Para $r 'hAnsi' }
        if ($r.Sym) { $used += $r.Sym }
        foreach ($f in $used) { if ($fonts.ContainsKey($f)) { $fonts[$f] += $r.Text } else { $fonts[$f] = $r.Text } }
    }
    return $fonts
}

# ---------------------------------------------------------------------------
# Is a font available to Word on this PC?
# ---------------------------------------------------------------------------

$script:FontCache = @{}
function Test-FontAvailable([string]$Name, $Doc) {
    if ($Doc.Embedded -contains $Name) { return $true }
    if ($script:FontCache.ContainsKey($Name)) { return $script:FontCache[$Name] }
    $found = $false
    $installed = New-Object Drawing.Text.InstalledFontCollection
    if (@($installed.Families | ForEach-Object { $_.Name }) -contains $Name) { $found = $true }
    if (-not $found) {
        # Fonts Office downloads for itself. Folders are named by family.
        $root = Join-Path $env:LOCALAPPDATA 'Microsoft\FontCache\4\CloudFonts'
        $dirs = @(Get-ChildItem -LiteralPath $root -Directory -ErrorAction SilentlyContinue |
            Where-Object { $Name -eq $_.Name -or $Name.StartsWith($_.Name + ' ') })
        foreach ($file in @($dirs | ForEach-Object { Get-ChildItem -LiteralPath $_.FullName -File -Recurse -ErrorAction SilentlyContinue })) {
            $c = New-Object Drawing.Text.PrivateFontCollection
            try {
                $c.AddFontFile($file.FullName)
                if (@($c.Families | ForEach-Object { $_.Name }) -contains $Name) { $found = $true }
            } catch { } finally { $c.Dispose() }
            if ($found) { break }
        }
    }
    $script:FontCache[$Name] = $found
    return $found
}

# ---------------------------------------------------------------------------
# Names, types, versions, partners
# ---------------------------------------------------------------------------

function Get-FileInfoFromName([string]$Name, $Rules) {
    $o = [pscustomobject]@{ Name = $Name; Type = 'Other'; IsMaster = $false; NameOk = $false; Company = $null; Role = $null; Version = 1 }
    foreach ($t in $Rules.Masters.Keys) {
        if ($Rules.Masters[$t] -eq $Name) { $o.Type = $t; $o.IsMaster = $true; $o.NameOk = $true; return $o }
    }
    $m = [regex]::Match($Name, $Rules.FileNamePattern)
    if ($m.Success) {
        $o.NameOk = $true; $o.Type = $m.Groups['type'].Value
        $o.Company = $m.Groups['company'].Value; $o.Role = $m.Groups['role'].Value
        if ($m.Groups['version'].Success) { $o.Version = [int]$m.Groups['version'].Value }
        return $o
    }
    foreach ($h in $Rules.TypeHints) { if ($Name -match $h.Pattern) { $o.Type = $h.Type; break } }
    return $o
}

# Newest file of a type for the same company and role, from the same folder or the selection.
function Find-Newest([string]$Folder, $Info, [string]$Type, $Rules, [string[]]$AlsoLookAt) {
    $files = @(Get-ChildItem -LiteralPath $Folder -Filter '*.docx' -File -ErrorAction SilentlyContinue | ForEach-Object { $_.FullName })
    $files = @($files + $AlsoLookAt | Where-Object { $_ } | Sort-Object -Unique)
    $best = $null; $bestVersion = 0
    foreach ($f in $files) {
        $i = Get-FileInfoFromName ([IO.Path]::GetFileName($f)) $Rules
        if (-not $i.NameOk -or $i.Type -ne $Type -or $i.IsMaster -ne $Info.IsMaster) { continue }
        if (-not $Info.IsMaster -and ($i.Company -ne $Info.Company -or $i.Role -ne $Info.Role)) { continue }
        # On a tie, prefer the copy that sits in the same folder.
        $here = [IO.Path]::GetDirectoryName($f) -eq $Folder
        if ($i.Version -gt $bestVersion -or ($i.Version -eq $bestVersion -and $here)) { $best = $f; $bestVersion = $i.Version }
    }
    return $best
}

function Get-HeaderLine($Doc, $Rules) {
    $lines = @($Doc.Body | Where-Object { $_.Text.Trim() })
    if ($lines.Count -lt $Rules.HeaderLineNumber) { return $null }
    return $lines[$Rules.HeaderLineNumber - 1]
}

# ---------------------------------------------------------------------------
# Matching Word's page numbers to the paragraphs read above
# ---------------------------------------------------------------------------

function Get-TextKey([string]$Text) { return ($Text -replace '[^\p{L}\p{N}]', '').ToLowerInvariant() }

function Set-Pages($Doc, $Measure) {
    $word = @($Measure.Paras)
    $keys = @($word | ForEach-Object { Get-TextKey $_.Text })
    $j = 0
    foreach ($p in $Doc.Body) {
        $key = Get-TextKey $p.Text
        for ($k = $j; $k -lt [Math]::Min($j + 6, $word.Count); $k++) {
            if ($keys[$k] -ceq $key) {
                $p.StartPage = [int]$word[$k].Start; $p.EndPage = [int]$word[$k].End
                $j = $k + 1
                break
            }
        }
    }
}

# ---------------------------------------------------------------------------
# Results
# ---------------------------------------------------------------------------

# Times is how often the match appears in the line.
function New-Finding([string]$Message, $Para, [string]$Match) {
    return [pscustomobject]@{ Message = $Message; Para = $Para; Match = $Match; Times = 1 }
}

function New-Check([string]$Id, [string]$Name, [string]$Status, $Findings, [string]$Note) {
    return [pscustomobject]@{ Id = $Id; Name = $Name; Status = $Status; Findings = @($Findings | Where-Object { $_ }); Note = $Note }
}

# Status is $Bad when there are findings, otherwise 'pass'.
function New-Result([string]$Id, [string]$Name, [string]$Bad, $Findings) {
    $f = @($Findings | Where-Object { $_ })
    return New-Check $Id $Name $(if ($f.Count) { $Bad } else { 'pass' }) $f ''
}

function Find-Pattern($Doc, [string]$Pattern, [bool]$CaseSensitive, [string]$Message, $Paras) {
    $opt = if ($CaseSensitive) { 'None' } else { 'IgnoreCase' }
    if ($null -eq $Paras) { $Paras = $Doc.Paras }
    foreach ($p in $Paras) {
        $seen = @{}
        foreach ($m in [regex]::Matches($p.Text, $Pattern, $opt)) {
            if ($seen.ContainsKey($m.Value)) { $seen[$m.Value].Times++; continue }
            $seen[$m.Value] = New-Finding $Message $p $m.Value
        }
        $seen.Values
    }
}

# ---------------------------------------------------------------------------
# FAIL checks, resume only
# ---------------------------------------------------------------------------

function Test-PageCount($Measure, $Rules) {
    $name = "No more than $($Rules.MaxPages) pages"
    if (-not $Measure.Ok) { return New-Check '1' $name 'notchecked' $null $Measure.Error }
    $f = if ($Measure.Pages -gt $Rules.MaxPages) { New-Finding "$($Measure.Pages) pages; the limit is $($Rules.MaxPages)." $null '' }
    return New-Result '1' $name 'fail' $f
}

# Splits a resume into sections, each with its heading and blocks.
function Get-Sections($Doc, $Rules) {
    $body = @($Doc.Body)
    $all = @($Rules.EmployerSections) + @($Rules.SingleBlockSections)
    $heads = @(for ($i = 0; $i -lt $body.Count; $i++) { if ($all -contains $body[$i].Text.Trim()) { $i } })
    for ($h = 0; $h -lt $heads.Count; $h++) {
        $start = $heads[$h] + 1
        $end = if ($h + 1 -lt $heads.Count) { $heads[$h + 1] - 1 } else { $body.Count - 1 }
        $title = $body[$heads[$h]].Text.Trim()
        $paras = @(if ($start -le $end) { $body[$start..$end] | Where-Object { $_.Text.Trim() } })
        $blocks = New-Object Collections.ArrayList
        if ($Rules.SingleBlockSections -contains $title) {
            if ($paras.Count) { [void]$blocks.Add([pscustomobject]@{ Name = $title; Paras = $paras }) }
        } else {
            $current = $null; $hasSubRoles = $false
            for ($i = 0; $i -lt $paras.Count; $i++) {
                $p = $paras[$i]
                $isStart = $false
                if (-not $p.IsBullet -and $p.Text -match $Rules.DatedLinePattern) {
                    $label = ($p.Text -split "`t")[0].Trim()
                    $next = if ($i + 1 -lt $paras.Count) { $paras[$i + 1] } else { $null }
                    # An employer is followed by a job title; a sub-role goes straight to bullets.
                    $titleNext = $next -and -not $next.IsBullet -and $next.Text -notmatch $Rules.DatedLinePattern
                    $named = $Rules.EmployersWithSubRoles -contains $label
                    $isStart = $named -or $titleNext -or -not $hasSubRoles
                    if ($isStart) { $hasSubRoles = $named }
                }
                if ($isStart -or -not $current) {
                    $current = [pscustomobject]@{ Name = ($p.Text -split "`t")[0].Trim(); Paras = @() }
                    [void]$blocks.Add($current)
                }
                $current.Paras += $p
            }
        }
        [pscustomobject]@{ Title = $title; Heading = $body[$heads[$h]]; Blocks = $blocks.ToArray() }
    }
}

function Test-Blocks($Doc, $Measure, $Rules) {
    $name = 'No page break inside a block'
    if (-not $Measure.Ok) { return New-Check '2' $name 'notchecked' $null $Measure.Error }
    $sections = @(Get-Sections $Doc $Rules)
    $titles = @($sections | ForEach-Object { $_.Title })
    $missing = @(@($Rules.EmployerSections) + @($Rules.SingleBlockSections) | Where-Object { $titles -notcontains $_ })
    $findings = @(); $unknown = @()
    foreach ($s in $sections) {
        $first = $true
        foreach ($b in $s.Blocks) {
            $ps = @($b.Paras)
            if (@($ps + $s.Heading | Where-Object { $null -eq $_.StartPage }).Count) { $unknown += $b.Name; $first = $false; continue }
            if ($first -and $s.Heading.EndPage -ne $ps[0].StartPage) {
                $findings += New-Finding "The $($s.Title) heading is on page $($s.Heading.EndPage), but $($b.Name) starts on page $($ps[0].StartPage)." $s.Heading ''
            }
            $first = $false
            $from = $ps[0].StartPage; $to = $ps[-1].EndPage
            if ($from -ne $to) {
                $cut = $ps | Where-Object { $_.EndPage -gt $from } | Select-Object -First 1
                $how = if ($cut.StartPage -eq $from) { 'The break falls inside this line' } else { "Page $($cut.StartPage) starts with this line" }
                $findings += New-Finding "$($b.Name) runs from page $from to page $to. ${how}:" $cut ''
            }
        }
    }
    $notes = @()
    if ($missing.Count) { $notes += "Section heading not found: $($missing -join ', ')." }
    if ($unknown.Count) { $notes += "Couldn't match these to Word's pages: $($unknown -join ', ')." }
    if ($findings.Count) { return New-Check '2' $name 'fail' $findings ($notes -join ' ') }
    if ($notes.Count) { return New-Check '2' $name 'notchecked' $null ($notes -join ' ') }
    return New-Check '2' $name 'pass' $null ''
}

function Format-Points([int]$Twentieths) { return ('{0:0.##} pt' -f ($Twentieths / 20)) }

function Test-BulletSpacing($Doc, $Rules) {
    $b = @($Doc.Body)
    $findings = for ($i = 0; $i -lt $b.Count; $i++) {
        if (-not $b[$i].IsBullet) { continue }
        $next = if ($i + 1 -lt $b.Count) { $b[$i + 1] } else { $null }
        $last = -not ($next -and $next.IsBullet)
        $want = if ($last) { $Rules.LastBulletSpaceAfter } else { $Rules.OtherBulletSpaceAfter }
        $have = $b[$i].After
        # Word drops the space between same-style paragraphs when this is on.
        if ($b[$i].Contextual -and $next -and $next.Style -eq $b[$i].Style) { $have = 0 }
        $which = if ($last) { 'The last bullet of a run' } else { 'A bullet that is not the last of its run' }
        if ($b[$i].AfterAuto) { New-Finding "$which has automatic spacing after it; it should have $(Format-Points $want)." $b[$i] '' }
        elseif ($have -ne $want) { New-Finding "$which has $(Format-Points $have) after it; it should have $(Format-Points $want)." $b[$i] '' }
    }
    return New-Result '3' 'Bullet spacing' 'fail' $findings
}

function Test-RuleLines($Doc, $Rules) {
    $color = '/' + [regex]::Escape($Rules.RuleLineColor) + '$'
    $body = @($Doc.Body)
    # Empty paragraphs don't separate two lines, so look past them.
    $list = @($body | Where-Object { $_.Text.Trim() -or $_.Border.top -match $color -or $_.Border.bottom -match $color })
    $findings = @()
    for ($i = 1; $i -lt $list.Count; $i++) {
        $a = $list[$i - 1]; $c = $list[$i]
        if ($a.Border.bottom -notmatch $color -or $c.Border.top -notmatch $color) { continue }
        # Word treats neighbors with identical borders as one box and draws no line between them.
        if ($a.BorderKey -eq $c.BorderKey -and [array]::IndexOf($body, $c) - [array]::IndexOf($body, $a) -eq 1) { continue }
        $findings += New-Finding 'Two rule lines meet above this line; there should be one.' $c ''
    }
    $final = @($body | Where-Object { $_.Text.Trim() })[-1]
    foreach ($p in $body) {
        if (-not $p.IsBullet) { continue }
        $bad = @('top', 'bottom', 'between' | Where-Object { $p.Border[$_] -match $color })
        if ($p -eq $final) { $bad = @($bad | Where-Object { $_ -ne 'bottom' }) }
        if ($bad.Count) { $findings += New-Finding "This bullet has a rule line ($($bad -join ', ')). Only the document's final line may have one." $p '' }
    }
    return New-Result '4' 'Rule lines' 'fail' $findings
}

# ---------------------------------------------------------------------------
# FAIL checks, all documents
# ---------------------------------------------------------------------------

function Test-Fonts($Doc, $Rules) {
    $findings = @()
    foreach ($k in 'major', 'minor') {
        $f = $Doc.Theme[$k]
        $label = if ($k -eq 'major') { 'heading' } else { 'body' }
        if ($f -and $Rules.AllowedFonts -notcontains $f) { $findings += New-Finding "The theme's $label font is $f." $null '' }
    }
    foreach ($p in $Doc.Paras) {
        $fonts = Get-ParaFonts $Doc $p
        foreach ($f in $fonts.Keys) {
            if ($Rules.AllowedFonts -contains $f) { continue }
            $t = $fonts[$f]
            $what = if ($t.Trim()) { 'Text' } else { 'A space or tab' }
            $findings += New-Finding "$what in $f." $p $(if ($t.Trim() -and $t.Length -lt $p.Text.Length) { $t } else { '' })
        }
    }
    return New-Result '5' "Only $($Rules.AllowedFonts -join ' or ')" 'fail' $findings
}

# Is bold on for this run? The nearest setting wins: the run, its styles, then the defaults.
function Test-RunBold($Doc, $Para, $Run) {
    $layers = New-Object Collections.ArrayList
    if ($Run.RPr) {
        [void]$layers.Add($Run.RPr)
        $rs = Get-WAttr (Get-WChild $Run.RPr 'rStyle') 'val'
        foreach ($s in (Get-StyleChain $Doc $rs)) { [void]$layers.Add($Doc.Styles[$s].RPr) }
    }
    foreach ($s in (Get-StyleChain $Doc $Para.Style)) { [void]$layers.Add($Doc.Styles[$s].RPr) }
    [void]$layers.Add($Doc.DocDefaultR)
    foreach ($l in $layers) { $b = Get-WChild $l 'b'; if ($b) { return (Test-WOn $b) } }
    return $false
}

# Bold on a space or tab can't be seen, so it isn't reported.
function Test-Bold($Doc, $Rules) {
    $name = 'Bold is off'
    if ($Rules.AllowBold) { return New-Check '10' $name 'na' $null 'The rules allow bold.' }
    $f = foreach ($p in $Doc.Paras) {
        $t = (-join ($p.Runs | Where-Object { Test-RunBold $Doc $p $_ } | ForEach-Object { $_.Text })).Trim()
        if ($t) { New-Finding 'Bold is on, and the rules turn it off.' $p $(if ($t.Length -lt $p.Text.Trim().Length) { $t } else { '' }) }
    }
    return New-Result '10' $name 'fail' $f
}

function Test-FileName($Info, $Rules) {
    if ($Info.IsMaster) { return New-Check '6' 'File name' 'pass' $null 'Master file, exempt.' }
    $f = if (-not $Info.NameOk) { New-Finding "The name should be $($Rules.FileNameConvention)." $null '' }
    return New-Result '6' 'File name' 'fail' $f
}

function Test-HeaderMatch($Info, [string]$Path, $Doc, $Rules, [string[]]$Selected) {
    $name = "Header line $($Rules.HeaderLineNumber) matches the partner document"
    if ($Info.Type -notin 'Resume', 'CoverLetter') { return New-Check '7' $name 'na' $null 'Applies to resumes and cover letters.' }
    if (-not $Info.NameOk) { return New-Check '7' $name 'notchecked' $null "The file name doesn't give a company and role, so there's no way to find its partner." }
    $folder = [IO.Path]::GetDirectoryName($Path)
    $otherType = if ($Info.Type -eq 'Resume') { 'CoverLetter' } else { 'Resume' }
    $otherWord = if ($otherType -eq 'Resume') { 'resume' } else { 'cover letter' }
    $partner = Find-Newest $folder $Info $otherType $Rules $Selected
    if (-not $partner) { return New-Check '7' $name 'notchecked' $null "No $otherWord found for this company and role in this folder." }
    $mine = Find-Newest $folder $Info $Info.Type $Rules $Selected
    $note = "Compared with $([IO.Path]::GetFileName($partner))."
    $myDoc = $Doc
    if ($mine -and [IO.Path]::GetFileName($mine) -ne [IO.Path]::GetFileName($Path)) {
        $myDoc = Read-Docx (Read-FileBytes $mine).Bytes
        $note = "This is not the newest version. Compared $([IO.Path]::GetFileName($mine)) with $([IO.Path]::GetFileName($partner))."
    }
    $a = Get-HeaderLine $myDoc $Rules
    $b = Get-HeaderLine (Read-Docx (Read-FileBytes $partner).Bytes) $Rules
    if (-not $a -or -not $b) { return New-Check '7' $name 'notchecked' $null "Couldn't find header line $($Rules.HeaderLineNumber) in both files. $note" }
    if ($a.Text.Trim() -ceq $b.Text.Trim()) { return New-Check '7' $name 'pass' $null $note }
    $f = New-Finding "The $otherWord says: $(($b.Text.Trim() -replace "`t", ' | '))" $a ''
    return New-Check '7' $name 'fail' $f $note
}

# A blank pattern matches every line, so blank entries are skipped. A mistyped entry, such as
# a plain word, has no pattern at all. It stays and flags every line, so the mistake shows.
# '' goes first in the comparison: the other way around, PowerShell takes an unquoted 0 for a blank.
function Select-Entries($List) { return @($List | Where-Object { $_ -and '' -ne $_.Pattern }) }

function Test-PatternList($Doc, [string]$Id, [string]$Name, $List) {
    $entries = @(Select-Entries $List)
    if (-not $entries.Count) { return New-Check $Id $Name 'na' $null 'The rules turn this off.' }
    $f = foreach ($r in $entries) { Find-Pattern $Doc $r.Pattern ([bool]$r['CaseSensitive']) "$($r.Name)." $null }
    return New-Result $Id $Name 'fail' $f
}

# ---------------------------------------------------------------------------
# Warnings
# ---------------------------------------------------------------------------

function Test-RepeatedVerbs($Doc, $Rules) {
    $groups = @{}
    foreach ($p in $Doc.Body) {
        if (-not $p.IsBullet) { continue }
        $w = [regex]::Match($p.Text.Trim(), '^[A-Za-z][A-Za-z-]*').Value
        if (-not $w -or $Rules.NotVerbs -contains $w) { continue }
        $k = $w.ToLowerInvariant()
        if (-not $groups.ContainsKey($k)) { $groups[$k] = @() }
        $groups[$k] += [pscustomobject]@{ Word = $w; Para = $p }
    }
    $f = foreach ($k in ($groups.Keys | Sort-Object)) {
        if ($groups[$k].Count -lt 2) { continue }
        foreach ($g in $groups[$k]) { New-Finding "$($groups[$k].Count) bullets start with `"$($g.Word)`"." $g.Para $g.Word }
    }
    return New-Result 'W1' 'Bullets that start with the same verb' 'warn' $f
}

# A rule with nothing left in it turns its check off, here and in the next three.
function Test-WatchText($Doc, $Rules) {
    $entries = @(Select-Entries $Rules.WatchText)
    if (-not $entries.Count) { return New-Check 'W2' 'Words to double-check' 'na' $null 'The rules turn this off.' }
    $f = foreach ($w in $entries) {
        foreach ($p in $Doc.Paras) {
            $t = $p.Text
            foreach ($e in $w['Exempt']) { $t = [regex]::Replace($t, [regex]::Escape($e), '', 'IgnoreCase') }
            $m = [regex]::Match($t, $w.Pattern, 'IgnoreCase')
            if ($m.Success) { New-Finding "$($w.Name)." $p $m.Value }
        }
    }
    return New-Result 'W2' 'Words to double-check' 'warn' $f
}

function Test-Months($Doc, $Rules) {
    if (-not $Rules.MonthPattern) { return New-Check 'W3' 'Months in job dates' 'na' $null 'The rules turn this off.' }
    $dated = @($Doc.Body | Where-Object { -not $_.IsBullet -and $_.Text -match $Rules.DatedLinePattern })
    $f = foreach ($p in $dated) {
        # Only the part after the tab holds the dates.
        $m = [regex]::Match(($p.Text -split "`t", 2)[1], $Rules.MonthPattern)
        if ($m.Success) { New-Finding 'A month in a job date; these should be years only.' $p $m.Value }
    }
    return New-Result 'W3' 'Months in job dates' 'warn' $f
}

function Test-NumberWords($Doc, $Rules) {
    $words = @($Rules.NumberWords | Where-Object { $_ })
    if (-not $words.Count) { return New-Check 'W4' 'Numbers written as words' 'na' $null 'The rules turn this off.' }
    $pattern = '\b(' + (($words | ForEach-Object { [regex]::Escape($_) }) -join '|') + ')\b'
    return New-Result 'W4' 'Numbers written as words' 'warn' (Find-Pattern $Doc $pattern $false 'A number written as a word.' $null)
}

function Test-British($Doc, $Rules) {
    $words = @($Rules.BritishSpellings | Where-Object { $_ })
    if (-not $words.Count) { return New-Check 'W5' 'British spellings' 'na' $null 'The rules turn this off.' }
    $parts = foreach ($s in $words) { if ($s.EndsWith('$')) { $s.TrimEnd('$') + '\b' } else { $s + '\w*' } }
    $pattern = '\b(?:' + ($parts -join '|') + ')'
    return New-Result 'W5' 'British spellings' 'warn' (Find-Pattern $Doc $pattern $false 'British spelling.' $null)
}

function Test-Markup($Doc) {
    $f = @()
    foreach ($p in $Doc.Paras) {
        $ns = New-Object Xml.XmlNamespaceManager($p.Node.OwnerDocument.NameTable)
        $ns.AddNamespace('w', $script:W)
        if ($p.Node.SelectSingleNode('.//w:commentReference', $ns)) { $f += New-Finding 'A comment.' $p '' }
        if ($p.Node.SelectSingleNode('.//w:ins|.//w:del|.//w:moveFrom|.//w:moveTo|.//w:rPrChange|.//w:pPrChange', $ns)) { $f += New-Finding 'A tracked change.' $p '' }
        $hl = -join ($p.Runs | Where-Object { $h = Get-WChild $_.RPr 'highlight'; $h -and (Get-WAttr $h 'val') -ne 'none' } | ForEach-Object { $_.Text })
        if ($hl) { $f += New-Finding 'Highlighted text.' $p $hl }
    }
    return New-Result 'W6' 'Comments, tracked changes, or highlighting' 'warn' $f
}

function Get-Tokens([string]$Text) {
    return @([regex]::Matches(($Text.ToLowerInvariant() -replace '&', ' and '), '[\p{L}\p{N}]+') | ForEach-Object { $_.Value })
}

function Test-CompanyNamed($Doc, $Info, $Rules) {
    $name = 'Cover letter names the company'
    if (-not $Info.Company) { return New-Check 'W7' $name $(if ($Info.IsMaster) { 'na' } else { 'notchecked' }) $null "The file name doesn't give a company." }
    $wanted = @($Info.Company) + @(if ($Rules.CompanyAliases.ContainsKey($Info.Company)) { $Rules.CompanyAliases[$Info.Company] })
    $wanted = @($wanted | ForEach-Object { (Get-Tokens $_) -join '' })
    $tokens = Get-Tokens (($Doc.Paras | ForEach-Object { $_.Text }) -join "`n")
    # Join neighboring words, so "Acme Robotics" matches "AcmeRobotics".
    for ($i = 0; $i -lt $tokens.Count; $i++) {
        $s = ''
        for ($j = $i; $j -lt [Math]::Min($i + 8, $tokens.Count); $j++) {
            $s += $tokens[$j]
            if ($wanted -contains $s) { return New-Check 'W7' $name 'pass' $null '' }
        }
    }
    return New-Check 'W7' $name 'warn' (New-Finding "`"$($Info.Company)`" doesn't appear in the letter." $null '') ''
}

function Get-LastParagraph($Doc, $Rules) {
    $lines = @($Doc.Body | Where-Object { $_.Text.Trim() })
    for ($i = $lines.Count - 1; $i -gt 0; $i--) { if ($lines[$i].Text -match $Rules.SignOffPattern) { return $lines[$i - 1] } }
    return $null
}

# ---------------------------------------------------------------------------
# Everything for one document
# ---------------------------------------------------------------------------

function Invoke-Checks([string]$Path, $Doc, $Info, $Measure, $Rules, [string[]]$Selected) {
    if ($Measure.Ok) { Set-Pages $Doc $Measure }
    $resume = $Info.Type -eq 'Resume'
    $checks = @()
    if ($resume) {
        $checks += Test-PageCount $Measure $Rules
        $checks += Test-Blocks $Doc $Measure $Rules
        $checks += Test-BulletSpacing $Doc $Rules
        $checks += Test-RuleLines $Doc $Rules
    }
    $checks += Test-Fonts $Doc $Rules
    $checks += Test-Bold $Doc $Rules
    $checks += Test-FileName $Info $Rules
    $checks += Test-HeaderMatch $Info $Path $Doc $Rules $Selected
    $checks += Test-PatternList $Doc '8' 'Banned words and characters' $Rules.BannedText
    $checks += Test-PatternList $Doc '9' 'Leftover placeholders' $Rules.Placeholders
    $checks += Test-RepeatedVerbs $Doc $Rules
    $checks += Test-WatchText $Doc $Rules
    if ($resume) { $checks += Test-Months $Doc $Rules }
    $checks += Test-NumberWords $Doc $Rules
    $checks += Test-British $Doc $Rules
    $checks += Test-Markup $Doc
    if ($Info.Type -eq 'CoverLetter') { $checks += Test-CompanyNamed $Doc $Info $Rules }
    return $checks
}

# Fonts the text asks for that Word can't find on this PC.
function Get-MissingFonts($Doc) {
    $used = @{}
    foreach ($p in $Doc.Body) { foreach ($f in (Get-ParaFonts $Doc $p).Keys) { $used[$f] = $true } }
    return @($used.Keys | Where-Object { -not (Test-FontAvailable $_ $Doc) } | Sort-Object)
}
