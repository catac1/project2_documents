param(
    [string]$Source = (Join-Path $PSScriptRoot "report_source.md"),
    [string]$Output = (Join-Path $PSScriptRoot "2차 프로젝트 결과 보고서.docx")
)

$ErrorActionPreference = "Stop"
$pandoc = (Get-Command pandoc -ErrorAction Stop).Source
$wNs = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
$rNs = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
$relNs = "http://schemas.openxmlformats.org/package/2006/relationships"
$ctNs = "http://schemas.openxmlformats.org/package/2006/content-types"

& $pandoc $Source `
    --from=markdown+yaml_metadata_block+implicit_figures+table_captions `
    --to=docx `
    --toc `
    --toc-depth=3 `
    --metadata=toc-title:목차 `
    --resource-path=$PSScriptRoot `
    --output=$Output

if ($LASTEXITCODE -ne 0 -or -not (Test-Path -LiteralPath $Output)) {
    throw "Pandoc did not create the report."
}

Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem

function Read-ZipText($zip, [string]$name) {
    $entry = $zip.GetEntry($name)
    if ($null -eq $entry) { throw "Missing DOCX part: $name" }
    $reader = New-Object System.IO.StreamReader($entry.Open(), [System.Text.Encoding]::UTF8)
    try { return $reader.ReadToEnd() } finally { $reader.Dispose() }
}

function Write-ZipText($zip, [string]$name, [string]$text) {
    $old = $zip.GetEntry($name)
    if ($null -ne $old) { $old.Delete() }
    $entry = $zip.CreateEntry($name, [System.IO.Compression.CompressionLevel]::Optimal)
    $utf8 = New-Object System.Text.UTF8Encoding($false)
    $writer = New-Object System.IO.StreamWriter($entry.Open(), $utf8)
    try { $writer.Write($text) } finally { $writer.Dispose() }
}

function Add-Or-UpdateStyle($styles, $ns, [string]$styleId, [int]$size, [string]$color, [bool]$bold, [bool]$center, [bool]$pageBreak) {
    $style = $styles.SelectSingleNode("//w:style[@w:styleId='$styleId']", $ns)
    if ($null -eq $style) { return }

    $rPr = $style.SelectSingleNode("w:rPr", $ns)
    if ($null -eq $rPr) {
        $rPr = $styles.CreateElement("w", "rPr", $script:wNs)
        [void]$style.AppendChild($rPr)
    }
    $fonts = $rPr.SelectSingleNode("w:rFonts", $ns)
    if ($null -eq $fonts) {
        $fonts = $styles.CreateElement("w", "rFonts", $script:wNs)
        [void]$rPr.PrependChild($fonts)
    }
    foreach ($attr in @("ascii", "hAnsi", "eastAsia", "cs")) { $fonts.SetAttribute($attr, $script:wNs, "맑은 고딕") }

    $sz = $rPr.SelectSingleNode("w:sz", $ns)
    if ($null -eq $sz) { $sz = $styles.CreateElement("w", "sz", $script:wNs); [void]$rPr.AppendChild($sz) }
    $sz.SetAttribute("val", $script:wNs, [string]$size)
    $szCs = $rPr.SelectSingleNode("w:szCs", $ns)
    if ($null -eq $szCs) { $szCs = $styles.CreateElement("w", "szCs", $script:wNs); [void]$rPr.AppendChild($szCs) }
    $szCs.SetAttribute("val", $script:wNs, [string]$size)
    if ($color) {
        $c = $rPr.SelectSingleNode("w:color", $ns)
        if ($null -eq $c) { $c = $styles.CreateElement("w", "color", $script:wNs); [void]$rPr.AppendChild($c) }
        $c.SetAttribute("val", $script:wNs, $color)
    }
    if ($bold -and $null -eq $rPr.SelectSingleNode("w:b", $ns)) {
        [void]$rPr.AppendChild($styles.CreateElement("w", "b", $script:wNs))
    }

    $pPr = $style.SelectSingleNode("w:pPr", $ns)
    if ($null -eq $pPr) { $pPr = $styles.CreateElement("w", "pPr", $script:wNs); [void]$style.InsertBefore($pPr, $rPr) }
    if ($center) {
        $jc = $pPr.SelectSingleNode("w:jc", $ns)
        if ($null -eq $jc) { $jc = $styles.CreateElement("w", "jc", $script:wNs); [void]$pPr.AppendChild($jc) }
        $jc.SetAttribute("val", $script:wNs, "center")
    }
    if ($pageBreak -and $null -eq $pPr.SelectSingleNode("w:pageBreakBefore", $ns)) {
        [void]$pPr.AppendChild($styles.CreateElement("w", "pageBreakBefore", $script:wNs))
    }
    if ($styleId -like "Heading*" -and $null -eq $pPr.SelectSingleNode("w:keepNext", $ns)) {
        [void]$pPr.AppendChild($styles.CreateElement("w", "keepNext", $script:wNs))
    }
}

function Set-PageSetup($xml, $ns, $sectPr) {
    $pgSz = $sectPr.SelectSingleNode("w:pgSz", $ns)
    if ($null -eq $pgSz) { $pgSz = $xml.CreateElement("w", "pgSz", $script:wNs); [void]$sectPr.AppendChild($pgSz) }
    $pgSz.SetAttribute("w", $script:wNs, "11906")
    $pgSz.SetAttribute("h", $script:wNs, "16838")
    $pgMar = $sectPr.SelectSingleNode("w:pgMar", $ns)
    if ($null -eq $pgMar) { $pgMar = $xml.CreateElement("w", "pgMar", $script:wNs); [void]$sectPr.AppendChild($pgMar) }
    $margins = @{ top="1247"; right="1247"; bottom="1134"; left="1247"; header="567"; footer="567"; gutter="0" }
    foreach ($key in $margins.Keys) { $pgMar.SetAttribute($key, $script:wNs, $margins[$key]) }
}

$outputFull = [System.IO.Path]::GetFullPath($Output)
$zip = [System.IO.Compression.ZipFile]::Open($outputFull, [System.IO.Compression.ZipArchiveMode]::Update)
try {
    [xml]$styles = Read-ZipText $zip "word/styles.xml"
    $styleNs = New-Object System.Xml.XmlNamespaceManager($styles.NameTable)
    $styleNs.AddNamespace("w", $wNs)
    Add-Or-UpdateStyle $styles $styleNs "Normal" 21 "222222" $false $false $false
    Add-Or-UpdateStyle $styles $styleNs "BodyText" 21 "222222" $false $false $false
    Add-Or-UpdateStyle $styles $styleNs "FirstParagraph" 21 "222222" $false $false $false
    Add-Or-UpdateStyle $styles $styleNs "Title" 56 "17324D" $true $true $false
    Add-Or-UpdateStyle $styles $styleNs "Subtitle" 32 "315B8A" $false $true $false
    Add-Or-UpdateStyle $styles $styleNs "Author" 26 "555555" $false $true $false
    Add-Or-UpdateStyle $styles $styleNs "Date" 24 "555555" $false $true $false
    Add-Or-UpdateStyle $styles $styleNs "Heading1" 34 "17324D" $true $false $true
    Add-Or-UpdateStyle $styles $styleNs "Heading2" 26 "315B8A" $true $false $false
    Add-Or-UpdateStyle $styles $styleNs "Heading3" 22 "40566B" $true $false $false
    Add-Or-UpdateStyle $styles $styleNs "TOCHeading" 36 "17324D" $true $true $false
    Write-ZipText $zip "word/styles.xml" $styles.OuterXml

    [xml]$document = Read-ZipText $zip "word/document.xml"
    $docNs = New-Object System.Xml.XmlNamespaceManager($document.NameTable)
    $docNs.AddNamespace("w", $wNs)
    $docNs.AddNamespace("r", $rNs)

    $dateParagraph = $document.SelectSingleNode("//w:p[w:pPr/w:pStyle[@w:val='Date']]", $docNs)
    if ($null -ne $dateParagraph) {
        $run = $document.CreateElement("w", "r", $wNs)
        $break = $document.CreateElement("w", "br", $wNs)
        $break.SetAttribute("type", $wNs, "page")
        [void]$run.AppendChild($break)
        [void]$dateParagraph.AppendChild($run)
    }

    $finalSect = $document.SelectSingleNode("/w:document/w:body/w:sectPr", $docNs)
    Set-PageSetup $document $docNs $finalSect
    $footerRef = $document.CreateElement("w", "footerReference", $wNs)
    $footerRef.SetAttribute("type", $wNs, "default")
    $footerRef.SetAttribute("id", $rNs, "rIdProject2Footer")
    [void]$finalSect.PrependChild($footerRef)
    $pgNum = $document.CreateElement("w", "pgNumType", $wNs)
    $pgNum.SetAttribute("start", $wNs, "1")
    [void]$finalSect.AppendChild($pgNum)

    $toc = $document.SelectSingleNode("//w:sdt[w:sdtPr/w:docPartObj/w:docPartGallery[@w:val='Table of Contents']]", $docNs)
    if ($null -ne $toc) {
        $paragraph = $document.CreateElement("w", "p", $wNs)
        $pPr = $document.CreateElement("w", "pPr", $wNs)
        $sect = $document.CreateElement("w", "sectPr", $wNs)
        $type = $document.CreateElement("w", "type", $wNs)
        $type.SetAttribute("val", $wNs, "nextPage")
        [void]$sect.AppendChild($type)
        Set-PageSetup $document $docNs $sect
        [void]$pPr.AppendChild($sect)
        [void]$paragraph.AppendChild($pPr)
        [void]$toc.ParentNode.InsertAfter($paragraph, $toc)
    }
    Write-ZipText $zip "word/document.xml" $document.OuterXml

    [xml]$rels = Read-ZipText $zip "word/_rels/document.xml.rels"
    $existingRel = $rels.Relationships.Relationship | Where-Object { $_.Id -eq "rIdProject2Footer" }
    if ($null -eq $existingRel) {
        $rel = $rels.CreateElement("Relationship", $relNs)
        $rel.SetAttribute("Id", "rIdProject2Footer")
        $rel.SetAttribute("Type", "http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer")
        $rel.SetAttribute("Target", "footer-project2.xml")
        [void]$rels.DocumentElement.AppendChild($rel)
    }
    Write-ZipText $zip "word/_rels/document.xml.rels" $rels.OuterXml

    [xml]$types = Read-ZipText $zip "[Content_Types].xml"
    $hasFooterType = $types.Types.Override | Where-Object { $_.PartName -eq "/word/footer-project2.xml" }
    if ($null -eq $hasFooterType) {
        $override = $types.CreateElement("Override", $ctNs)
        $override.SetAttribute("PartName", "/word/footer-project2.xml")
        $override.SetAttribute("ContentType", "application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml")
        [void]$types.DocumentElement.AppendChild($override)
    }
    Write-ZipText $zip "[Content_Types].xml" $types.OuterXml

    $footerXml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:ftr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Malgun Gothic" w:hAnsi="Malgun Gothic" w:eastAsia="맑은 고딕"/><w:sz w:val="18"/></w:rPr><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p></w:ftr>'
    Write-ZipText $zip "word/footer-project2.xml" $footerXml

    [xml]$settings = Read-ZipText $zip "word/settings.xml"
    $settingsNs = New-Object System.Xml.XmlNamespaceManager($settings.NameTable)
    $settingsNs.AddNamespace("w", $wNs)
    $update = $settings.SelectSingleNode("/w:settings/w:updateFields", $settingsNs)
    if ($null -eq $update) {
        $update = $settings.CreateElement("w", "updateFields", $wNs)
        [void]$settings.DocumentElement.AppendChild($update)
    }
    $update.SetAttribute("val", $wNs, "true")
    Write-ZipText $zip "word/settings.xml" $settings.OuterXml
}
finally {
    $zip.Dispose()
}

Write-Output $outputFull
