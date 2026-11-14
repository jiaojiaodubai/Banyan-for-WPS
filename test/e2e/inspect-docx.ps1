# 拆包分析 WPS 保存的 .docx：验证尾注引用、域、story 归属、书目位置与样式引用。
#
# 用法：pwsh -NoProfile -File .\test\e2e\inspect-docx.ps1 [-DocxDir <目录>]
# 退出码：0 = 所有断言通过；1 = 有失败。

param(
    [string]$DocxDir = (Join-Path $env:TEMP "banyan-e2e\docx")
)

Add-Type -AssemblyName System.IO.Compression.FileSystem

$script:W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"

function Read-DocxPart($Zip, [string]$Name) {
    $entry = $Zip.GetEntry($Name)
    if (-not $entry) { return $null }
    $reader = New-Object System.IO.StreamReader($entry.Open())
    try { return $reader.ReadToEnd() } finally { $reader.Close() }
}

function ConvertTo-XmlDocument([string]$Text) {
    $doc = New-Object System.Xml.XmlDocument
    $doc.PreserveWhitespace = $true
    $doc.LoadXml($Text)
    return $doc
}

# 注意：XmlNamespaceManager 实现 IEnumerable，直接 return 会被 PowerShell 展开成数组，
# 必须用逗号包装成单元素返回。
function New-WordNamespaces($Xml) {
    $ns = New-Object System.Xml.XmlNamespaceManager($Xml.NameTable)
    [void]$ns.AddNamespace("w", $script:W_NS)
    return ,$ns
}

function Get-FieldCodes($Xml, $Ns) {
    $codes = New-Object System.Collections.ArrayList
    foreach ($instr in $Xml.SelectNodes("//w:instrText", $Ns)) {
        $code = [string]$instr.InnerText
        if ($code -match "BANYAN_") { [void]$codes.Add($code.Trim()) }
    }
    foreach ($simple in $Xml.SelectNodes("//w:fldSimple", $Ns)) {
        $instr = $simple.GetAttribute("instr", $script:W_NS)
        if ($instr -and $instr -match "BANYAN_") { [void]$codes.Add($instr.Trim()) }
    }
    return $codes.ToArray()
}

function Get-ParagraphText($Paragraph, $Ns) {
    $builder = New-Object System.Text.StringBuilder
    foreach ($t in $Paragraph.SelectNodes(".//w:t", $Ns)) { [void]$builder.Append($t.InnerText) }
    return $builder.ToString()
}

function Get-StyleNameMap($StylesXml) {
    $map = @{}
    if (-not $StylesXml) { return $map }
    $ns = New-WordNamespaces $StylesXml
    foreach ($style in $StylesXml.SelectNodes("//w:style", $ns)) {
        $id = $style.GetAttribute("styleId", $script:W_NS)
        $nameNode = $style.SelectSingleNode("w:name", $ns)
        if ($id -and $nameNode) { $map[$id] = $nameNode.GetAttribute("val", $script:W_NS) }
    }
    return $map
}

function Get-BodyOutline($DocumentXml) {
    $ns = New-WordNamespaces $DocumentXml
    $outline = New-Object System.Collections.ArrayList
    foreach ($paragraph in $DocumentXml.SelectNodes("//w:body/w:p", $ns)) {
        $text = Get-ParagraphText $paragraph $ns
        $markers = New-Object System.Collections.ArrayList
        if ($paragraph.SelectNodes(".//w:endnoteReference", $ns).Count -gt 0) { [void]$markers.Add("ENDNOTE-REF") }
        if ($paragraph.SelectNodes(".//w:footnoteReference", $ns).Count -gt 0) { [void]$markers.Add("FOOTNOTE-REF") }
        if ($paragraph.SelectSingleNode("w:pPr/w:sectPr", $ns)) { [void]$markers.Add("SECT-BREAK") }
        foreach ($instr in $paragraph.SelectNodes(".//w:instrText", $ns)) {
            $code = [string]$instr.InnerText
            if ($code -match "BANYAN_CITATION") { [void]$markers.Add("CITATION-FIELD") }
            if ($code -match "BANYAN_BIBLIOGRAPHY") { [void]$markers.Add("BIBLIOGRAPHY-FIELD") }
            if ($code -match "Banyan章节分隔符|Banyan chapter break") { [void]$markers.Add("CHAPTER-BREAK") }
        }
        $pStyleNode = $paragraph.SelectSingleNode("w:pPr/w:pStyle", $ns)
        $pStyle = if ($pStyleNode) { $pStyleNode.GetAttribute("val", $script:W_NS) } else { "" }
        if ($markers.Count -eq 0 -and -not $text) { continue }
        [void]$outline.Add([pscustomobject]@{
            text = $text.Substring(0, [Math]::Min(40, $text.Length))
            markers = ($markers -join "+")
            styleId = $pStyle
        })
    }
    return $outline.ToArray()
}

function Get-NoteSummary($NotesXml, [string]$NoteTag) {
    if (-not $NotesXml) { return $null }
    $ns = New-WordNamespaces $NotesXml
    $notes = New-Object System.Collections.ArrayList
    foreach ($note in $NotesXml.SelectNodes("//w:$NoteTag", $ns)) {
        $codes = Get-FieldCodes $note $ns
        $textBuilder = New-Object System.Text.StringBuilder
        foreach ($t in $note.SelectNodes(".//w:t", $ns)) { [void]$textBuilder.Append($t.InnerText) }
        [void]$notes.Add([pscustomobject]@{
            id = $note.GetAttribute("id", $script:W_NS)
            type = $note.GetAttribute("type", $script:W_NS)
            text = $textBuilder.ToString()
            codeCount = $codes.Count
            codes = $codes
        })
    }
    return $notes.ToArray()
}

function Test-Condition([string]$Name, [bool]$Condition, [string]$Detail = "") {
    if ($Condition) {
        Write-Host ("[PASS] " + $Name + $(if ($Detail) { " — $Detail" } else { "" }))
        return $true
    }
    Write-Host ("[FAIL] " + $Name + $(if ($Detail) { " — $Detail" } else { "" }))
    return $false
}

if (-not (Test-Path $DocxDir)) {
    Write-Output ("[FAIL] docx dir not found: " + $DocxDir)
    exit 1
}

$docxFiles = Get-ChildItem $DocxDir -Filter *.docx | Sort-Object Name
if ($docxFiles.Count -eq 0) {
    Write-Output ("[FAIL] no .docx files in " + $DocxDir)
    exit 1
}

$allOk = $true
$reports = New-Object System.Collections.ArrayList

foreach ($file in $docxFiles) {
    Write-Output ("=== " + $file.Name + " ===")
    $zip = [System.IO.Compression.ZipFile]::OpenRead($file.FullName)
    try {
        $documentXml = ConvertTo-XmlDocument (Read-DocxPart $zip "word/document.xml")
        $documentNs = New-WordNamespaces $documentXml
        $stylesText = Read-DocxPart $zip "word/styles.xml"
        $stylesXml = if ($stylesText) { ConvertTo-XmlDocument $stylesText } else { $null }
        $styleMap = Get-StyleNameMap $stylesXml

        $endnotesText = Read-DocxPart $zip "word/endnotes.xml"
        $endnotesXml = if ($endnotesText) { ConvertTo-XmlDocument $endnotesText } else { $null }
        $footnotesText = Read-DocxPart $zip "word/footnotes.xml"
        $footnotesXml = if ($footnotesText) { ConvertTo-XmlDocument $footnotesText } else { $null }

        # WPS 把文档级尾注位置写在 word/settings.xml 的 w:endnotePr 里（Word 也可能写在 sectPr）。
        $settingsText = Read-DocxPart $zip "word/settings.xml"
        $settingsXml = if ($settingsText) { ConvertTo-XmlDocument $settingsText } else { $null }
        $settingsPositions = New-Object System.Collections.ArrayList
        $settingsEndnoteEntries = 0
        if ($settingsXml) {
            $settingsNs = New-WordNamespaces $settingsXml
            foreach ($pos in $settingsXml.SelectNodes("//w:endnotePr/w:pos", $settingsNs)) {
                [void]$settingsPositions.Add($pos.GetAttribute("val", $script:W_NS))
            }
            $settingsEndnoteEntries = $settingsXml.SelectNodes("//w:endnotePr/w:endnote", $settingsNs).Count
        }

        $bodyCodes = Get-FieldCodes $documentXml $documentNs
        $endnoteCodes = @()
        if ($endnotesXml) {
            $endnoteNs = New-WordNamespaces $endnotesXml
            $endnoteCodes = Get-FieldCodes $endnotesXml $endnoteNs
        }
        $footnoteCodes = @()
        if ($footnotesXml) {
            $footnoteNs = New-WordNamespaces $footnotesXml
            $footnoteCodes = Get-FieldCodes $footnotesXml $footnoteNs
        }

        $sectPrCount = $documentXml.SelectNodes("//w:sectPr", $documentNs).Count
        $endnoteRefs = $documentXml.SelectNodes("//w:body//w:endnoteReference", $documentNs).Count
        $footnoteRefs = $documentXml.SelectNodes("//w:body//w:footnoteReference", $documentNs).Count

        $positions = New-Object System.Collections.ArrayList
        foreach ($pos in $documentXml.SelectNodes("//w:sectPr/w:endnotePr/w:pos", $documentNs)) {
            [void]$positions.Add($pos.GetAttribute("val", $script:W_NS))
        }
        # OOXML 默认尾注位置是 docEnd；WPS 在默认值时不写 w:pos，只写非默认的 sectEnd。
        $positionsAll = ((@($positions) + @($settingsPositions)) -join ",")
        if (-not $positionsAll -and ($settingsEndnoteEntries -gt 0 -or $endnoteRefs -gt 0)) {
            $positionsAll = "docEnd(default)"
        }

        $bookmarks = New-Object System.Collections.ArrayList
        foreach ($bookmark in $documentXml.SelectNodes("//w:bookmarkStart", $documentNs)) {
            $name = $bookmark.GetAttribute("name", $script:W_NS)
            if ($name -like "Banyan_*") { [void]$bookmarks.Add($name) }
        }
        if ($endnotesXml) {
            $bookmarkNs = New-WordNamespaces $endnotesXml
            foreach ($bookmark in $endnotesXml.SelectNodes("//w:bookmarkStart", $bookmarkNs)) {
                $name = $bookmark.GetAttribute("name", $script:W_NS)
                if ($name -like "Banyan_*") { [void]$bookmarks.Add($name) }
            }
        }

        $info = [pscustomobject]@{
            name = [System.IO.Path]::GetFileNameWithoutExtension($file.Name)
            path = $file.FullName
            endnotePositions = ($positions -join ",")
            endnotePositionsAll = $positionsAll
            sectPrCount = $sectPrCount
            settingsEndnoteEntries = $settingsEndnoteEntries
            endnoteRefs = $endnoteRefs
            footnoteRefs = $footnoteRefs
            bodyCitationFields = @($bodyCodes | Where-Object { $_ -match "BANYAN_CITATION" })
            bodyBibliographyFields = @($bodyCodes | Where-Object { $_ -match "BANYAN_BIBLIOGRAPHY" })
            endnoteCitationFields = @($endnoteCodes | Where-Object { $_ -match "BANYAN_CITATION" })
            endnoteBibliographyFields = @($endnoteCodes | Where-Object { $_ -match "BANYAN_BIBLIOGRAPHY" })
            footnoteCitationFields = @($footnoteCodes | Where-Object { $_ -match "BANYAN_CITATION" })
            footnoteBibliographyFields = @($footnoteCodes | Where-Object { $_ -match "BANYAN_BIBLIOGRAPHY" })
            endnotes = Get-NoteSummary $endnotesXml "endnote"
            footnotes = Get-NoteSummary $footnotesXml "footnote"
            bookmarks = $bookmarks.ToArray()
            outline = Get-BodyOutline $documentXml
            styleNames = $styleMap
        }
    }
    finally {
        $zip.Dispose()
    }

    [void]$reports.Add($info)

    Write-Output ("  endnotePositions=" + $info.endnotePositionsAll + " endnoteRefs=" + $info.endnoteRefs + " footnoteRefs=" + $info.footnoteRefs)
    Write-Output ("  bodyCitations=" + $info.bodyCitationFields.Count + " bodyBibs=" + $info.bodyBibliographyFields.Count +
        " endnoteCitations=" + $info.endnoteCitationFields.Count + " endnoteBibs=" + $info.endnoteBibliographyFields.Count +
        " footnoteCitations=" + $info.footnoteCitationFields.Count + " footnoteBibs=" + $info.footnoteBibliographyFields.Count +
        " bookmarks=" + $info.bookmarks.Count)
    foreach ($line in $info.outline) {
        $styleName = if ($line.styleId -and $info.styleNames.ContainsKey($line.styleId)) { $info.styleNames[$line.styleId] } else { "" }
        Write-Output ("  [{0}] {1} (style={2} / {3})" -f $line.markers, $line.text, $line.styleId, $styleName)
    }

    switch ($info.name) {
        "section-end" {
            $allOk = (Test-Condition "section-end: endnotePr pos=sectEnd" ($info.endnotePositionsAll -match "sectEnd") $info.endnotePositionsAll) -and $allOk
            $allOk = (Test-Condition "section-end: 2 body endnote references" ($info.endnoteRefs -eq 2) $info.endnoteRefs) -and $allOk
            $allOk = (Test-Condition "section-end: 2 endnote citations in endnotes part" ($info.endnoteCitationFields.Count -eq 2) $info.endnoteCitationFields.Count) -and $allOk
            $allOk = (Test-Condition "section-end: main-text bibliography present" ($info.bodyBibliographyFields.Count -ge 2) $info.bodyBibliographyFields.Count) -and $allOk
            $sectBreakIndex = -1; $firstBibIndex = -1; $bibIndex = 0
            foreach ($entry in $info.outline) { if ($sectBreakIndex -lt 0 -and $entry.markers -match "SECT-BREAK") { $sectBreakIndex = $bibIndex }; if ($firstBibIndex -lt 0 -and $entry.markers -match "BIBLIOGRAPHY-FIELD") { $firstBibIndex = $bibIndex }; $bibIndex++ }
            $allOk = (Test-Condition "section-end: bibliography block sits after the section break" ($sectBreakIndex -ge 0 -and $firstBibIndex -gt $sectBreakIndex) ("sect=" + $sectBreakIndex + " bib=" + $firstBibIndex)) -and $allOk
            $allOk = (Test-Condition "section-end: no bibliography inside endnotes part" ($info.endnoteBibliographyFields.Count -eq 0) $info.endnoteBibliographyFields.Count) -and $allOk
        }
        "document-end" {
            $allOk = (Test-Condition "document-end: endnotePr pos=docEnd" ($info.endnotePositionsAll -match "docEnd") $info.endnotePositionsAll) -and $allOk
            $allOk = (Test-Condition "document-end: 2 body endnote references" ($info.endnoteRefs -eq 2) $info.endnoteRefs) -and $allOk
            $allOk = (Test-Condition "document-end: bibliography lives in endnotes part" ($info.endnoteBibliographyFields.Count -ge 2) $info.endnoteBibliographyFields.Count) -and $allOk
            $allOk = (Test-Condition "document-end: no main-text bibliography" ($info.bodyBibliographyFields.Count -eq 0) $info.bodyBibliographyFields.Count) -and $allOk
        }
        "document-end-before" {
            $allOk = (Test-Condition "document-end-before: endnotePr pos=docEnd" ($info.endnotePositionsAll -match "docEnd") $info.endnotePositionsAll) -and $allOk
            $allOk = (Test-Condition "document-end-before: 2 body endnote references" ($info.endnoteRefs -eq 2) $info.endnoteRefs) -and $allOk
            $allOk = (Test-Condition "document-end-before: main-text bibliography present" ($info.bodyBibliographyFields.Count -ge 2) $info.bodyBibliographyFields.Count) -and $allOk
            $allOk = (Test-Condition "document-end-before: no endnote-area bibliography" ($info.endnoteBibliographyFields.Count -eq 0) $info.endnoteBibliographyFields.Count) -and $allOk
        }        "footnote-to-endnote" {
            $allOk = (Test-Condition "footnote-to-endnote: 2 endnote references in body" ($info.endnoteRefs -eq 2) $info.endnoteRefs) -and $allOk
            $allOk = (Test-Condition "footnote-to-endnote: endnote citations present" ($info.endnoteCitationFields.Count -eq 2) $info.endnoteCitationFields.Count) -and $allOk
            $allOk = (Test-Condition "footnote-to-endnote: main-text bibliography retained" ($info.bodyBibliographyFields.Count -ge 2) $info.bodyBibliographyFields.Count) -and $allOk
            $allOk = (Test-Condition "footnote-to-endnote: no note-story bibliography residue" (($info.endnoteBibliographyFields.Count + $info.footnoteBibliographyFields.Count) -eq 0) ($info.endnoteBibliographyFields.Count + $info.footnoteBibliographyFields.Count)) -and $allOk
        }
        "endnote-to-footnote" {
            $allOk = (Test-Condition "endnote-to-footnote: footnote references in body" ($info.footnoteRefs -eq 1) $info.footnoteRefs) -and $allOk
            $allOk = (Test-Condition "endnote-to-footnote: footnote citations present" ($info.footnoteCitationFields.Count -eq 1) $info.footnoteCitationFields.Count) -and $allOk
            $allOk = (Test-Condition "endnote-to-footnote: no footnote-area bibliography residue" ($info.footnoteBibliographyFields.Count -eq 0) $info.footnoteBibliographyFields.Count) -and $allOk
        }
        default {
            Write-Output ("[WARN] unknown fixture: " + $info.name)
        }
    }
    Write-Output ""
}

$reportPath = Join-Path $DocxDir "inspect-report.json"
$reports | ConvertTo-Json -Depth 8 | Set-Content -Path $reportPath -Encoding utf8
Write-Output ("[INFO] report: " + $reportPath)

if ($allOk) {
    Write-Output "[SUMMARY] docx structure checks passed"
    exit 0
}
Write-Output "[SUMMARY] docx structure checks failed"
exit 1
