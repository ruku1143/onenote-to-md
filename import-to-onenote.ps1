<#
.SYNOPSIS
  Step 2 of 2: create a NEW OneNote notebook from the files md2one.py prepared.

.DESCRIPTION
  Uses the desktop OneNote app on this PC (its local COM interface). Nothing goes over the
  network and no Microsoft account setup is needed. The script only creates: a new notebook
  folder (it refuses to use one that already exists), its section groups, sections and pages.
  It never opens, changes or deletes any other notebook.

.EXAMPLE
  powershell -ExecutionPolicy Bypass -File import-to-onenote.ps1 -Stage stage -Notebook "C:\OneNoteImport\My notes" -DryRun
  powershell -ExecutionPolicy Bypass -File import-to-onenote.ps1 -Stage stage -Notebook "C:\OneNoteImport\My notes"
#>
# SPDX-License-Identifier: MIT
[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)][string]$Stage,
    [Parameter(Mandatory = $true)][string]$Notebook,
    [switch]$DryRun
)

$ErrorActionPreference = 'Stop'
$ns = 'http://schemas.microsoft.com/office/onenote/2013/onenote'
$cftNotebook = 1; $cftFolder = 2; $cftSection = 3

function Assert-SafeName([string]$name) {
    if ([string]::IsNullOrWhiteSpace($name) -or $name -match '[\\/:*?"<>|]' -or $name -match '^\.+$') {
        throw "Unsafe name in manifest: '$name'"
    }
}

# ---------------------------------------------------------------- read what md2one.py prepared
$Stage = [IO.Path]::GetFullPath($Stage)
$manifestPath = Join-Path $Stage 'manifest.json'
if (-not (Test-Path -LiteralPath $manifestPath)) {
    throw "No manifest.json in $Stage. Run md2one.py first."
}
$manifest = [IO.File]::ReadAllText($manifestPath, [Text.Encoding]::UTF8) | ConvertFrom-Json
$Notebook = [IO.Path]::GetFullPath($Notebook)
if (Test-Path -LiteralPath $Notebook) {
    throw "$Notebook already exists. Choose a new folder name so nothing existing is changed."
}
$total = 0
foreach ($sec in $manifest.sections) {
    foreach ($g in $sec.groups) { Assert-SafeName $g }
    Assert-SafeName $sec.name
    foreach ($pg in $sec.pages) {
        if ($pg.file -notmatch '^pages/\d+\.xml$') { throw "Unexpected page file in manifest: $($pg.file)" }
        $total++
    }
}

Write-Host "Notebook: $Notebook"
foreach ($sec in $manifest.sections) {
    $path = (@($sec.groups) + $sec.name) -join ' > '
    Write-Host ("  {0,-60} {1,4} pages" -f $path, @($sec.pages).Count)
}
Write-Host "$total pages in total."
if ($DryRun) { Write-Host "`nDry run: nothing was created."; return }

# ---------------------------------------------------------------- talk to desktop OneNote
try {
    $on = New-Object -ComObject OneNote.Application
} catch {
    throw "Could not start the desktop OneNote app. Install or open OneNote (Microsoft 365 / OneNote 2016); the 'OneNote for Windows 10' app has no COM interface."
}

function Merge-Defs([xml]$doc, [xml]$existing, [string]$defName, [string]$refXPath, [string]$refAttr) {
    # Our page XML numbers its styles/tags from 0. A new page already has some (e.g. PageTitle),
    # so reuse same-named ones and renumber ours after the existing ones.
    $nsmE = New-Object Xml.XmlNamespaceManager($existing.NameTable); $nsmE.AddNamespace('one', $ns)
    $nsmD = New-Object Xml.XmlNamespaceManager($doc.NameTable); $nsmD.AddNamespace('one', $ns)
    $have = @{}; $max = -1
    foreach ($d in $existing.SelectNodes("//one:$defName", $nsmE)) {
        $i = [int]$d.GetAttribute('index'); $have[$d.GetAttribute('name')] = $i
        if ($i -gt $max) { $max = $i }
    }
    $map = @{}
    foreach ($d in @($doc.SelectNodes("/one:Page/one:$defName", $nsmD))) {
        $old = $d.GetAttribute('index'); $name = $d.GetAttribute('name')
        if ($have.ContainsKey($name)) {
            $map[$old] = [string]$have[$name]
            [void]$d.ParentNode.RemoveChild($d)
        } else {
            $max++; $map[$old] = [string]$max; $have[$name] = $max
            $d.SetAttribute('index', [string]$max)
        }
    }
    foreach ($n in @($doc.SelectNodes($refXPath, $nsmD))) {
        $v = $n.GetAttribute($refAttr)
        if ($map.ContainsKey($v)) { $n.SetAttribute($refAttr, $map[$v]) }
    }
}

$nbId = ''
$on.OpenHierarchy($Notebook, '', [ref]$nbId, $cftNotebook)
$groupIds = @{}
$done = 0; $failed = @(); $metaSkipped = 0; $simplified = @()

foreach ($sec in $manifest.sections) {
    $parent = $nbId; $key = ''
    foreach ($g in $sec.groups) {
        $key += '\' + $g
        if (-not $groupIds.ContainsKey($key)) {
            $gid = ''
            $on.OpenHierarchy($g, $parent, [ref]$gid, $cftFolder)
            $groupIds[$key] = $gid
        }
        $parent = $groupIds[$key]
    }
    $secId = ''
    $on.OpenHierarchy("$($sec.name).one", $parent, [ref]$secId, $cftSection)
    Write-Host ("{0} ..." -f ((@($sec.groups) + $sec.name) -join ' > '))

    foreach ($pg in $sec.pages) {
        $pageId = ''
        try {
            $file = Join-Path $Stage ($pg.file -replace '/', '\')
            [xml]$doc = [IO.File]::ReadAllText($file, [Text.Encoding]::UTF8)
            $on.CreateNewPage($secId, [ref]$pageId, 0)
            $current = ''
            $on.GetPageContent($pageId, [ref]$current)
            [xml]$existing = $current
            Merge-Defs $doc $existing 'QuickStyleDef' '//one:OE[@quickStyleIndex]' 'quickStyleIndex'
            Merge-Defs $doc $existing 'TagDef' '//one:Tag[@index]' 'index'
            $doc.DocumentElement.SetAttribute('ID', $pageId)
            try {
                $on.UpdatePageContent($doc.OuterXml)
            } catch {
                # Retry once without images, paragraph alignment and box positions, so one odd
                # picture or layout setting does not cost the whole page's text.
                $nsm = New-Object Xml.XmlNamespaceManager($doc.NameTable); $nsm.AddNamespace('one', $ns)
                $changed = $false
                foreach ($img in @($doc.SelectNodes('//one:Image', $nsm))) {
                    $t = $doc.CreateElement('one', 'T', $ns)
                    [void]$t.AppendChild($doc.CreateCDataSection('[image could not be imported]'))
                    [void]$img.ParentNode.ReplaceChild($t, $img); $changed = $true
                }
                foreach ($oe in @($doc.SelectNodes('//one:OE[@alignment]', $nsm))) {
                    $oe.RemoveAttribute('alignment'); $changed = $true
                }
                foreach ($n in @($doc.SelectNodes('//one:Outline/one:Position | //one:Outline/one:Size', $nsm))) {
                    [void]$n.ParentNode.RemoveChild($n); $changed = $true
                }
                if (-not $changed) { throw }
                $on.UpdatePageContent($doc.OuterXml)
                $simplified += $pg.title
                Write-Warning "Page '$($pg.title)': imported without its images/alignment/box positions ($($_.Exception.Message))"
            }
            $done++
        } catch {
            $failed += "$($pg.title): $($_.Exception.Message)"
            Write-Warning "Page '$($pg.title)' failed: $($_.Exception.Message)"
            continue
        }
        # Best effort: sub-page level and original creation date. Older OneNote versions may refuse.
        $attrs = ''
        if ($pg.level -gt 1) { $attrs += " pageLevel=`"$([int]$pg.level)`"" }
        $created = $pg.created
        if ($created -is [datetime]) {  # PowerShell 7's ConvertFrom-Json turns ISO strings into dates
            $created = $created.ToUniversalTime().ToString("yyyy-MM-dd'T'HH:mm:ss.fff'Z'", [Globalization.CultureInfo]::InvariantCulture)
        }
        if ($created -and "$created" -match '^\d{4}-\d\d-\d\dT\d\d:\d\d:\d\d\.\d{3}Z$') { $attrs += " dateTime=`"$created`"" }
        if ($attrs) {
            try {
                $on.UpdatePageContent("<one:Page xmlns:one=`"$ns`" ID=`"$pageId`"$attrs/>")
            } catch { $metaSkipped++ }
        }
    }
}

Write-Host ""
Write-Host "$done of $total pages imported into $Notebook"
if ($simplified.Count) { Write-Host "$($simplified.Count) pages were imported without their images/alignment/box positions (see warnings above)." }
if ($metaSkipped) { Write-Host "$metaSkipped pages kept default sub-page level / date (OneNote refused to set them)." }
if ($failed.Count) {
    Write-Host "$($failed.Count) pages failed (an empty page with that title may be left in the section):"
    $failed | ForEach-Object { Write-Host "  $_" }
}
[void][Runtime.InteropServices.Marshal]::ReleaseComObject($on)
