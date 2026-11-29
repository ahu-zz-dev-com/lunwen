Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem

$mdPath   = 'E:\硕士论文\哲哲论文\人工智能赋能职教创新人才培养体系构建研究_毕业论文草稿.md'
$docxPath = 'E:\硕士论文\哲哲论文\湖南师范大学硕士论文_刘哲_202480020448_人工智能赋能职教创新人才培养体系构建研究_v2.docx'

function Esc([string]$s) {
    if ($null -eq $s) { return '' }
    return $s.Replace('&','&amp;').Replace('<','&lt;').Replace('>','&gt;').Replace('"','&quot;').Replace("'",'&apos;')
}

function Run {
    param([string]$Text, [string]$EA='宋体', [string]$Ascii='Times New Roman', [int]$Sz=24, [bool]$B=$false, [bool]$I=$false)
    $t = Esc $Text
    $bTag = ''; if ($B) { $bTag = '<w:b/>' }
    $iTag = ''; if ($I) { $iTag = '<w:i/>' }
    return '<w:r><w:rPr><w:rFonts w:ascii="'+$Ascii+'" w:hAnsi="'+$Ascii+'" w:eastAsia="'+$EA+'"/><w:sz w:val="'+$Sz+'"/><w:szCs w:val="'+$Sz+'"/>'+$bTag+$iTag+'</w:rPr><w:t xml:space="preserve">'+$t+'</w:t></w:r>'
}

function Para {
    param([string]$Runs, [string]$Align='', [int]$Before=0, [int]$After=0, [string]$LineRule='', [int]$Line=0,
          [int]$FirstChars=0, [int]$HangingChars=0, [bool]$PageBreakBefore=$false, [int]$Outline=-1)
    $props = ''
    if ($Outline -ge 0) { $props += '<w:outlineLvl w:val="'+$Outline+'"/>' }
    if ($Align -ne '') { $props += '<w:jc w:val="'+$Align+'"/>' }
    $spacing = ''
    if ($Before -gt 0) { $spacing += ' w:before="'+$Before+'"' }
    if ($After -gt 0)  { $spacing += ' w:after="'+$After+'"' }
    if ($LineRule -ne '') { $spacing += ' w:line="'+$Line+'" w:lineRule="'+$LineRule+'"' }
    if ($spacing -ne '') { $props += '<w:spacing'+$spacing+'/>' }
    if ($FirstChars -gt 0) {
        $fl = [int][math]::Round($FirstChars * 24 / 10)
        $props += '<w:ind w:firstLineChars="'+$FirstChars+'" w:firstLine="'+$fl+'"/>'
    }
    if ($HangingChars -gt 0) {
        $hg = [int][math]::Round($HangingChars * 21 / 10)
        $props += '<w:ind w:hangingChars="'+$HangingChars+'" w:hanging="'+$hg+'"/>'
    }
    if ($PageBreakBefore) { $props += '<w:pageBreakBefore/>' }
    if ($props -ne '') { $props = '<w:pPr>'+$props+'</w:pPr>' }
    return '<w:p>'+$props+$Runs+'</w:p>'
}

function Body([string]$text) { return (Para (Run $text '宋体' 'Times New Roman' 24 $false $false) 'both' 0 0 'exact' 480 200) }
function Chapter([string]$text) { return (Para (Run $text '黑体' 'Times New Roman' 32 $false $false) 'center' 480 480 '' 0 0 0 $true 0) }
function Section([string]$text) { return (Para (Run $text '黑体' 'Times New Roman' 30 $false $false) 'center' 240 240 '' 0 0 0 $false 1) }
function Level3([string]$text) { return (Para (Run $text '黑体' 'Times New Roman' 28 $false $false) 'both' 120 60 '' 0 200 0 $false 2) }
function Level4([string]$text) { return (Para (Run $text '楷体' 'Times New Roman' 28 $true $false) 'both' 60 60 '' 0 200) }

$titleZh = '人工智能赋能职教创新人才培养体系构建研究——以C市NF职院航空旅游专业为例'
$titleEn = 'Research on the Construction of Innovative Talent Cultivation System Empowered by Artificial Intelligence in Vocational Education: A Case Study of the Aviation Tourism Program of NF Vocational and Technical College in C City'

# ---------- read source ----------
$src = Get-Content -LiteralPath $mdPath -Encoding UTF8

function Get-Block($lines, [string]$marker) {
    $idx = 0
    for ($k = 0; $k -lt $lines.Count; $k++) { if ($lines[$k] -match $marker) { $idx = $k; break } }
    $out = @()
    for ($k = $idx + 1; $k -lt $lines.Count; $k++) {
        if ($lines[$k].Trim() -eq '---') { break }
        if ($lines[$k] -match '^## ') { break }
        if ($lines[$k].Trim() -eq '') { continue }
        $out += $lines[$k]
    }
    return ($out -join ' ')
}

$zhAbstract = (Get-Block $src '^## 摘要$') -replace '^\*\*关键词：\*\*.*$', ''
$zhAbstract = ($zhAbstract -replace '\*\*关键词：\*\*.*$','').Trim()
$enAbstract = (Get-Block $src '^## Abstract$') -replace '\*\*Keywords:\*\*.*$', ''
$enAbstract = ($enAbstract -replace '\*\*Keywords:\*\*.*$','').Trim()
$kwZh = '人工智能赋能；职业教育；创新型人才；治理体系；航空旅游专业'
$kwEn = 'AI empowerment; vocational education; innovative talents; governance system; aviation tourism program'

# ---------- front matter ----------
$body = New-Object System.Text.StringBuilder

# cover
$cover = @(
    (Para (Run '湖南师范大学' '宋体' 'Times New Roman' 32 $true $false) 'center' 0 0 'auto' 360),
    (Para (Run '专业学位硕士研究生学位论文' '宋体' 'Times New Roman' 84 $true $false) 'center' 240 240 'auto' 720),
    (Para (Run '' '宋体' 'Times New Roman' 24 $false $false) 'center' 240 240),
    (Para (Run $titleZh '宋体' 'Times New Roman' 44 $true $false) 'center' 120 120 'auto' 720),
    (Para (Run $titleEn 'Times New Roman' 'Times New Roman' 44 $true $false) 'center' 120 120 'auto' 600),
    (Para (Run '' '宋体' 'Times New Roman' 24 $false $false) 'center' 240 240),
    (Para (Run '专业类别：公共管理硕士' '宋体' 'Times New Roman' 32 $false $false) 'center' 60 60 'auto' 480),
    (Para (Run '专业领域：教育行政管理' '宋体' 'Times New Roman' 32 $false $false) 'center' 60 60 'auto' 480),
    (Para (Run '研究生姓名：刘哲' '宋体' 'Times New Roman' 32 $false $false) 'center' 60 60 'auto' 480),
    (Para (Run '导师姓名、职称：毛新志 教授' '宋体' 'Times New Roman' 32 $false $false) 'center' 60 60 'auto' 480),
    (Para (Run '实践导师姓名、职称：　　　　　　　　' '宋体' 'Times New Roman' 32 $false $false) 'center' 60 60 'auto' 480),
    (Para (Run '' '宋体' 'Times New Roman' 24 $false $false) 'center' 360 360),
    (Para (Run '湖南师范大学学位评定委员会办公室' '宋体' 'Times New Roman' 28 $false $false) 'center' 60 60 'auto' 480),
    (Para (Run '二〇二六年六月' '宋体' 'Times New Roman' 28 $false $false) 'center' 60 60 'auto' 480)
)
foreach ($p in $cover) { [void]$body.Append($p) }

# classification page
$cls = @(
    (Para (Run '' '宋体' 'Times New Roman' 24 $false $false) 'left'),
    (Para (Run '分 类 号　　C93' '宋体' 'Times New Roman' 24 $false $false) 'left' 120 60),
    (Para (Run '密　　级　　公开' '宋体' 'Times New Roman' 24 $false $false) 'left' 60 60),
    (Para (Run '学校代码　　10542' '宋体' 'Times New Roman' 24 $false $false) 'left' 60 60),
    (Para (Run '学　　号　　202480020448' '宋体' 'Times New Roman' 24 $false $false) 'left' 60 60)
)
foreach ($p in $cls) { [void]$body.Append($p) }

# title page
$tp = @(
    (Para (Run '' '宋体' 'Times New Roman' 24 $false $false) 'center' 360 360),
    (Para (Run $titleZh '黑体' 'Times New Roman' 44 $false $false) 'center' 120 120 'auto' 720),
    (Para (Run $titleEn 'Times New Roman' 'Times New Roman' 44 $false $false) 'center' 120 120 'auto' 600),
    (Para (Run '' '宋体' 'Times New Roman' 24 $false $false) 'center' 240 240),
    (Para (Run '研究生姓名：刘哲' '楷体' 'Times New Roman' 32 $false $false) 'center' 60 60 'auto' 480),
    (Para (Run '指导教师姓名、职称：毛新志 教授' '楷体' 'Times New Roman' 32 $false $false) 'center' 60 60 'auto' 480),
    (Para (Run '学科专业：公共管理' '楷体' 'Times New Roman' 32 $false $false) 'center' 60 60 'auto' 480),
    (Para (Run '研究方向：教育行政管理' '楷体' 'Times New Roman' 32 $false $false) 'center' 60 60 'auto' 480),
    (Para (Run '' '宋体' 'Times New Roman' 24 $false $false) 'center' 360 360),
    (Para (Run '湖南师范大学学位评定委员会办公室' '宋体' 'Times New Roman' 28 $false $false) 'center' 60 60 'auto' 480),
    (Para (Run '二〇二六年六月' '宋体' 'Times New Roman' 28 $false $false) 'center' 60 60 'auto' 480)
)
foreach ($p in $tp) { [void]$body.Append($p) }

# abstract page (page break before)
[void]$body.Append((Para (Run '摘　要' '黑体' 'Times New Roman' 32 $false $false) 'center' 240 240 'auto' 360 0 0 $true))
[void]$body.Append((Para (Run $zhAbstract '宋体' 'Times New Roman' 28 $false $false) 'both' 0 0 'auto' 360 200))
[void]$body.Append((Para ((Run '关键词：' '黑体' 'Times New Roman' 28 $false $false)+(Run $kwZh '宋体' 'Times New Roman' 28 $false $false)) 'both' 120 0 'auto' 360))

# abstract (english) page
[void]$body.Append((Para (Run 'ABSTRACT' 'Times New Roman' 'Times New Roman' 32 $true $false) 'center' 240 240 'auto' 360 0 0 $true))
[void]$body.Append((Para (Run $enAbstract 'Times New Roman' 'Times New Roman' 28 $false $false) 'both' 0 0 'auto' 360 200))
[void]$body.Append((Para ((Run 'Key Words: ' 'Times New Roman' 'Times New Roman' 28 $true $false)+(Run $kwEn 'Times New Roman' 'Times New Roman' 28 $false $false)) 'both' 120 0 'auto' 360))

# table of contents page
[void]$body.Append((Para (Run '目　录' '黑体' 'Times New Roman' 32 $false $false) 'center' 240 240 'auto' 360 0 0 $true))
$tocField = '<w:r><w:fldChar w:fldCharType="begin" w:dirty="true"/></w:r><w:r><w:instrText xml:space="preserve"> TOC \o "1-3" \h \z \u </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>（请右键此处选择“更新域”，更新整个目录）</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>'
[void]$body.Append('<w:p><w:pPr><w:spacing w:line="360" w:lineRule="auto"/></w:pPr>'+$tocField+'</w:p>')

# ---------- main body from md ----------
$start = -1; $end = -1
for ($i = 0; $i -lt $src.Count; $i++) {
    if ($src[$i] -match '^# 第一章 ' -and $start -lt 0) { $start = $i }
    if ($src[$i] -match '^# 参考文献') { $end = $i; break }
}

$inCode = $false
for ($i = $start; $i -lt $end; $i++) {
    $line = $src[$i].TrimEnd()
    if ($line.Trim() -eq '') { continue }
    if ($line.Trim() -eq '---') { continue }
    if ($line -match '^```') { $inCode = -not $inCode; continue }
    if ($inCode) {
        [void]$body.Append((Para (Run $line.Trim() '宋体' 'Times New Roman' 21 $false $false) 'center' 0 0 'exact' 360))
        continue
    }
    if ($line -match '^#### （(.+)$') { [void]$body.Append((Level4 ('（'+$Matches[1]))); continue }
    if ($line -match '^#### (.+)$') { [void]$body.Append((Level4 $Matches[1])); continue }
    if ($line -match '^### (.+)$') { [void]$body.Append((Level3 $Matches[1])); continue }
    if ($line -match '^## (.+)$') { [void]$body.Append((Section $Matches[1])); continue }
    if ($line -match '^# (.+)$') { [void]$body.Append((Chapter $Matches[1])); continue }
    if ($line -match '^> (.+)$') { [void]$body.Append((Body $Matches[1])); continue }
    if ($line -match '^- (.+)$') { [void]$body.Append((Body $Matches[1])); continue }
    [void]$body.Append((Body $line.Trim()))
}

# ---------- references ----------
[void]$body.Append((Para (Run '参考文献' '黑体' 'Times New Roman' 32 $false $false) 'center' 480 480 '' 0 0 0 $true 0))
$refIdx = -1
for ($i = 0; $i -lt $src.Count; $i++) { if ($src[$i] -match '^# 参考文献') { $refIdx = $i; break } }
for ($i = $refIdx + 1; $i -lt $src.Count; $i++) {
    $line = $src[$i].TrimEnd().Trim()
    if ($line -match '^\[\d+\]') {
        [void]$body.Append((Para (Run $line '仿宋' 'Times New Roman' 21 $false $false) 'both' 0 0 'exact' 480 0 200))
    }
    elseif ($line -match '^## (.+)$') {
        [void]$body.Append((Para (Run $Matches[1] '黑体' 'Times New Roman' 24 $false $false) 'both' 120 60 '' 0 200))
    }
    if ($line -match '^# 附录') { break }
}

# ---------- appendix ----------
[void]$body.Append((Para (Run '附　录' '黑体' 'Times New Roman' 32 $false $false) 'center' 480 480 '' 0 0 0 $true 0))
$appIdx = -1
for ($i = 0; $i -lt $src.Count; $i++) { if ($src[$i] -match '^# 附录') { $appIdx = $i; break } }
for ($i = $appIdx + 1; $i -lt $src.Count; $i++) {
    $line = $src[$i].TrimEnd()
    if ($line.Trim() -eq '') { continue }
    if ($line.Trim() -eq '---') { continue }
    if ($line -match '^## (.+)$') { [void]$body.Append((Para (Run $Matches[1] '黑体' 'Times New Roman' 28 $false $false) 'both' 120 60 '' 0 200)); continue }
    [void]$body.Append((Body $line.Trim()))
}

# ---------- closing sections ----------
[void]$body.Append((Para (Run '致　谢' '黑体' 'Times New Roman' 32 $false $false) 'center' 480 480 '' 0 0 0 $true 0))
$thanks = @(
    '本论文是在导师毛新志教授的悉心指导下完成的。从选题、开题、调研设计到论文撰写与修改，毛老师都给予了耐心细致的指导和宝贵的建议，其严谨治学的态度和宽厚待人的品格使我受益匪浅。谨向导师致以诚挚的敬意和衷心的感谢。',
    '感谢湖南师范大学政治与公共管理学院的各位老师，在课程学习、专业训练和论文写作中给予我的教导与帮助。感谢C市NF职业技术学院航空旅游专业的师生、合作企业代表在调研中提供的支持与配合。',
    '感谢家人和朋友一直以来的理解、鼓励与陪伴。由于本人学识有限，论文中难免存在疏漏与不足，恳请各位专家批评指正。'
)
foreach ($t in $thanks) { [void]$body.Append((Body $t)) }

[void]$body.Append((Para (Run '作者简历' '黑体' 'Times New Roman' 32 $false $false) 'center' 480 480 '' 0 0 0 $true 0))
$bio = @(
    '刘哲，男，湖南师范大学政治与公共管理学院公共管理专业硕士研究生，研究方向为教育行政管理。',
    '2024年9月进入湖南师范大学政治与公共管理学院攻读公共管理硕士专业学位。在读期间系统学习了公共管理学、公共政策分析、教育行政管理等课程，结合工作实践与调研完成本学位论文。',
    '【待补充：在读期间科研成果、获奖情况、工作经历等个人资料。】'
)
foreach ($t in $bio) { [void]$body.Append((Body $t)) }

[void]$body.Append((Para (Run '湖南师范大学学位论文原创性声明与版权使用授权书' '黑体' 'Times New Roman' 32 $false $false) 'center' 480 480 '' 0 0 0 $true 0))
$decl = @(
    '本人郑重声明：所呈交的学位论文，是本人在导师指导下，独立进行研究工作所取得的成果。除文中已经注明引用的内容外，本论文不含任何其他个人或集体已经发表或撰写过的作品成果。对本文的研究作出重要贡献的个人和集体，均已在文中以明确方式标明。本人完全意识到本声明的法律结果由本人承担。',
    '本人同意湖南师范大学根据相关规定保留和使用本学位论文，并向主管部门或相关机构送交论文的纸质版和电子版，允许论文被查阅和借阅；本人授权湖南师范大学可以将本学位论文的全部或部分内容编入有关数据库进行检索，可以采用影印、缩印或其他复制手段保存和汇编本学位论文。',
    '作者签名：　　　　　　　　日期：　　年　　月　　日',
    '导师签名：　　　　　　　　日期：　　年　　月　　日'
)
foreach ($t in $decl) { [void]$body.Append((Body $t)) }

[void]$body.Append((Para (Run '学位论文数据集' '黑体' 'Times New Roman' 32 $false $false) 'center' 480 480 '' 0 0 0 $true 0))
$dataset = @(
    '分类号：C93　　密级：公开',
    '学校代码：10542　　学号：202480020448',
    '学位类别：公共管理硕士　　学科专业：公共管理　　研究方向：教育行政管理',
    '论文题目：人工智能赋能职教创新人才培养体系构建研究——以C市NF职院航空旅游专业为例',
    '关键词：人工智能赋能；职业教育；创新型人才；治理体系；航空旅游专业',
    '作者：刘哲　　导师：毛新志 教授',
    '答辩委员会主席：　　（待填）　　评阅人：　　（待填）',
    '学位授予单位：湖南师范大学　　学位授予日期：二〇二六年六月'
)
foreach ($t in $dataset) { [void]$body.Append((Body $t)) }

# ---------- document xml ----------
$documentXml = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
$($body.ToString())
    <w:sectPr>
      <w:pgSz w:w="11906" w:h="16838"/>
      <w:pgMar w:top="1440" w:right="1800" w:bottom="1440" w:left="1800" w:header="720" w:footer="720" w:gutter="0"/>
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
</Types>
"@

$rootRels = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>
"@

if (Test-Path -LiteralPath $docxPath) { Remove-Item -LiteralPath $docxPath -Force }
$zip = [System.IO.Compression.ZipFile]::Open($docxPath, 'Create')
$entries = @{
    '[Content_Types].xml' = $contentTypes
    '_rels/.rels' = $rootRels
    'word/document.xml' = $documentXml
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
'created formatted docx: ' + $docxPath
