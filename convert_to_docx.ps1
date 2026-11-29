Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem

$mdPath = 'E:\硕士论文\哲哲论文\人工智能赋能职教创新人才培养体系构建研究_毕业论文草稿.md'
$docxPath = 'E:\硕士论文\哲哲论文\人工智能赋能职教创新人才培养体系构建研究_毕业论文草稿.docx'

function Escape-Xml([string]$s) {
    if ($null -eq $s) { return '' }
    return $s.Replace('&','&amp;').Replace('<','&lt;').Replace('>','&gt;').Replace('"','&quot;').Replace("'",'&apos;')
}

$lines = Get-Content -LiteralPath $mdPath -Encoding UTF8
$sb = New-Object System.Text.StringBuilder

foreach ($raw in $lines) {
    $line = $raw
    if ($line -eq '') {
        [void]$sb.Append('<w:p><w:pPr><w:pStyle w:val="Normal"/></w:pPr></w:p>')
        continue
    }
    if ($line -eq '---') { continue }
    if ($line -match '^```') { continue }
    if ($line -match '^# (.*)$') {
        $text = Escape-Xml $Matches[1]
        [void]$sb.Append("<w:p><w:pPr><w:pStyle w:val=""Heading1""/></w:pPr><w:r><w:t xml:space=""preserve"">$text</w:t></w:r></w:p>")
        continue
    }
    if ($line -match '^## (.*)$') {
        $text = Escape-Xml $Matches[1]
        [void]$sb.Append("<w:p><w:pPr><w:pStyle w:val=""Heading2""/></w:pPr><w:r><w:t xml:space=""preserve"">$text</w:t></w:r></w:p>")
        continue
    }
    if ($line -match '^### (.*)$') {
        $text = Escape-Xml $Matches[1]
        [void]$sb.Append("<w:p><w:pPr><w:pStyle w:val=""Heading3""/></w:pPr><w:r><w:t xml:space=""preserve"">$text</w:t></w:r></w:p>")
        continue
    }
    if ($line -match '^- (.*)$') {
        $text = Escape-Xml $Matches[1]
        [void]$sb.Append("<w:p><w:pPr><w:pStyle w:val=""ListParagraph""/></w:pPr><w:r><w:t xml:space=""preserve"">• $text</w:t></w:r></w:p>")
        continue
    }
    if ($line -match '^> (.*)$') {
        $text = Escape-Xml $Matches[1]
        [void]$sb.Append("<w:p><w:pPr><w:pStyle w:val=""Normal""/></w:pPr><w:r><w:t xml:space=""preserve"">$text</w:t></w:r></w:p>")
        continue
    }
    $text = Escape-Xml $line
    [void]$sb.Append("<w:p><w:pPr><w:pStyle w:val=""Normal""/></w:pPr><w:r><w:t xml:space=""preserve"">$text</w:t></w:r></w:p>")
}

$body = $sb.ToString()

$documentXml = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
$body
    <w:sectPr>
      <w:pgSz w:w="11906" w:h="16838"/>
      <w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>
    </w:sectPr>
  </w:body>
</w:document>
"@

$contentTypes = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
</Types>
"@

$rootRels = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>
"@

$stylesXml = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:docDefaults>
    <w:rPrDefault>
      <w:rPr><w:rFonts w:ascii="Times New Roman" w:eastAsia="宋体" w:hAnsi="Times New Roman"/><w:sz w:val="24"/><w:szCs w:val="24"/></w:rPr>
    </w:rPrDefault>
    <w:pPrDefault>
      <w:pPr><w:spacing w:line="360" w:lineRule="auto"/></w:pPr>
    </w:pPrDefault>
  </w:docDefaults>
  <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>
  <w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/><w:pPr><w:pageBreakBefore/><w:outlineLvl w:val="0"/><w:spacing w:before="240" w:after="120"/></w:pPr><w:rPr><w:rFonts w:eastAsia="黑体"/><w:b/><w:sz w:val="32"/><w:szCs w:val="32"/></w:rPr></w:style>
  <w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/><w:pPr><w:outlineLvl w:val="1"/><w:spacing w:before="200" w:after="100"/></w:pPr><w:rPr><w:rFonts w:eastAsia="黑体"/><w:b/><w:sz w:val="28"/><w:szCs w:val="28"/></w:rPr></w:style>
  <w:style w:type="paragraph" w:styleId="Heading3"><w:name w:val="heading 3"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/><w:pPr><w:outlineLvl w:val="2"/><w:spacing w:before="160" w:after="80"/></w:pPr><w:rPr><w:rFonts w:eastAsia="黑体"/><w:b/><w:sz w:val="24"/><w:szCs w:val="24"/></w:rPr></w:style>
  <w:style w:type="paragraph" w:styleId="ListParagraph"><w:name w:val="List Paragraph"/><w:basedOn w:val="Normal"/><w:qFormat/><w:pPr><w:ind w:left="480"/><w:spacing w:before="40" w:after="40"/></w:pPr></w:style>
</w:styles>
"@

$documentRels = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>
"@

if (Test-Path -LiteralPath $docxPath) { Remove-Item -LiteralPath $docxPath -Force }
$zip = [System.IO.Compression.ZipFile]::Open($docxPath, 'Create')
$entries = @{
    '[Content_Types].xml' = $contentTypes
    '_rels/.rels' = $rootRels
    'word/document.xml' = $documentXml
    'word/styles.xml' = $stylesXml
    'word/_rels/document.xml.rels' = $documentRels
}
foreach ($name in $entries.Keys) {
    $entry = $zip.CreateEntry($name)
    $stream = $entry.Open()
    $writer = New-Object System.IO.StreamWriter($stream, [System.Text.Encoding]::UTF8)
    $writer.Write($entries[$name])
    $writer.Dispose()
    $stream.Dispose()
}
$zip.Dispose()
'created docx'
