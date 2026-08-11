# Emits the TechNext .docx document templates by hand-building OOXML.
# Reads the same $TEMPLATES definition as gen-docs.ps1 by dot-sourcing it, so the
# .md and .docx versions can never drift apart.
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.IO.Compression.FileSystem

$hub  = "G:\Shared drives\Marketing\00. TechNext Folder\04. TechNext Branding\Brand Hub"
$docs = "$hub\docs"
$logo = "$hub\assets\logo\Transparent\wide-blue.png"

# --- pull in the template definitions (the .md generator also writes its files;
#     that is fine and keeps both formats in lockstep) ---
. "$PSScriptRoot\gen-docs.ps1" | Out-Null

$ENTITY = 'TechNext Pte. Ltd.'
$UEN    = '202699888G'
$ADDR   = '261 Waterloo Street #03-36, Singapore 180261'
$FOOT   = "$ENTITY   |   UEN $UEN   |   $ADDR"

$BLUE = '3167CA'
$INK  = '1F1F3D'
$GREY = '767676'

function X([string]$s){
  if ($null -eq $s) { return '' }
  $s.Replace('&','&amp;').Replace('<','&lt;').Replace('>','&gt;')
}

# A4 portrait, 2.5cm margins (1417 twips)
$SECTPR = @"
<w:sectPr>
<w:headerReference w:type="default" r:id="rId2"/>
<w:footerReference w:type="default" r:id="rId3"/>
<w:pgSz w:w="11906" w:h="16838"/>
<w:pgMar w:top="1417" w:right="1417" w:bottom="1417" w:left="1417" w:header="708" w:footer="708" w:gutter="0"/>
</w:sectPr>
"@

function Para([string]$text,[hashtable]$o=@{}){
  $sz    = if($o.sz){$o.sz}else{21}          # half-points: 21 = 10.5pt
  $color = if($o.color){$o.color}else{'333333'}
  $bold  = if($o.bold){'<w:b/>'}else{''}
  $caps  = if($o.caps){'<w:caps/>'}else{''}
  $spc   = if($o.spacing){$o.spacing}else{'<w:spacing w:after="120" w:line="276" w:lineRule="auto"/>'}
  $align = if($o.align){"<w:jc w:val=""$($o.align)""/>"}else{''}
  $ind   = if($o.indent){"<w:ind w:left=""$($o.indent)"" w:hanging=""283""/>"}else{''}
  $bdr   = if($o.rule){'<w:pBdr><w:bottom w:val="single" w:sz="6" w:space="4" w:color="'+$BLUE+'"/></w:pBdr>'}else{''}
  $ls    = if($o.track){'<w:spacing w:val="30"/>'}else{''}
  "<w:p><w:pPr>$spc$align$ind$bdr</w:pPr><w:r><w:rPr>$bold$caps<w:color w:val=""$color""/><w:sz w:val=""$sz""/>$ls</w:rPr><w:t xml:space=""preserve"">$(X $text)</w:t></w:r></w:p>"
}

function FieldPara([string]$k,[string]$v){
  '<w:p><w:pPr><w:spacing w:after="60" w:line="276" w:lineRule="auto"/></w:pPr>' +
  "<w:r><w:rPr><w:b/><w:color w:val=""$INK""/><w:sz w:val=""21""/></w:rPr><w:t xml:space=""preserve"">$(X $k): </w:t></w:r>" +
  "<w:r><w:rPr><w:color w:val=""333333""/><w:sz w:val=""21""/></w:rPr><w:t xml:space=""preserve"">$(X $v)</w:t></w:r></w:p>"
}

function Tbl([array]$rows){
  $cols = $rows[0].Count
  $w = [int](9072 / $cols)
  $grid = ($rows[0] | ForEach-Object { "<w:gridCol w:w=""$w""/>" }) -join ''
  $sb = "<w:tbl><w:tblPr><w:tblW w:w=""9072"" w:type=""dxa""/>" +
        "<w:tblBorders>" +
        "<w:top w:val=""single"" w:sz=""4"" w:color=""DDDDDD""/>" +
        "<w:left w:val=""none"" w:sz=""0"" w:color=""auto""/>" +
        "<w:bottom w:val=""single"" w:sz=""4"" w:color=""DDDDDD""/>" +
        "<w:right w:val=""none"" w:sz=""0"" w:color=""auto""/>" +
        "<w:insideH w:val=""single"" w:sz=""4"" w:color=""EEEEEE""/>" +
        "<w:insideV w:val=""none"" w:sz=""0"" w:color=""auto""/>" +
        "</w:tblBorders></w:tblPr><w:tblGrid>$grid</w:tblGrid>"
  for($r=0; $r -lt $rows.Count; $r++){
    $isHdr = ($r -eq 0)
    $shade = if($isHdr){'<w:shd w:val="clear" w:color="auto" w:fill="EAF0FB"/>'}else{''}
    $sb += "<w:tr>"
    foreach($cell in $rows[$r]){
      $bold  = if($isHdr){'<w:b/>'}else{''}
      $col   = if($isHdr){$BLUE}else{'333333'}
      $sb += "<w:tc><w:tcPr><w:tcW w:w=""$w"" w:type=""dxa""/>$shade</w:tcPr>" +
             "<w:p><w:pPr><w:spacing w:before=""60"" w:after=""60""/></w:pPr>" +
             "<w:r><w:rPr>$bold<w:color w:val=""$col""/><w:sz w:val=""19""/></w:rPr>" +
             "<w:t xml:space=""preserve"">$(X $cell)</w:t></w:r></w:p></w:tc>"
    }
    $sb += "</w:tr>"
  }
  $sb + "</w:tbl>" + (Para ' ' @{spacing='<w:spacing w:after="0"/>'})
}

function SigBlock([string]$a,[string]$b){
  (Para 'SIGNED' @{bold=$true;caps=$true;sz=20;color=$BLUE;track=$true;spacing='<w:spacing w:before="360" w:after="140"/>'}) +
  (Tbl @(
    @("For and on behalf of $a", "For and on behalf of $b"),
    @('Signature:', 'Signature:'),
    @('', ''),
    @('Name: [Full name]', 'Name: [Full name]'),
    @('Title: [Job title]', 'Title: [Job title]'),
    @('Date: [DD Month YYYY]', 'Date: [DD Month YYYY]')
  ))
}

# ---------- static parts ----------
$CT = @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
<Default Extension="xml" ContentType="application/xml"/>
<Default Extension="png" ContentType="image/png"/>
<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
<Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>
<Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>
</Types>
'@

$RELS = @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>
'@

$DOCRELS = @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/>
<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer1.xml"/>
</Relationships>
'@

$HDRRELS = @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/logo.png"/>
</Relationships>
'@

$STYLES = @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
<w:docDefaults><w:rPrDefault><w:rPr>
<w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:cs="Arial"/>
<w:sz w:val="21"/><w:szCs w:val="21"/><w:color w:val="333333"/>
</w:rPr></w:rPrDefault>
<w:pPrDefault><w:pPr><w:spacing w:after="120" w:line="276" w:lineRule="auto"/></w:pPr></w:pPrDefault>
</w:docDefaults>
<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>
</w:styles>
'@

$NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" ' +
      'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ' +
      'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" ' +
      'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ' +
      'xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"'

# logo at 38mm wide, aspect 1000:200
$cx = 1368000; $cy = [int]($cx * 200 / 1000)
$HEADER = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:hdr $NS>
<w:p><w:pPr><w:spacing w:after="0"/></w:pPr><w:r><w:drawing>
<wp:inline distT="0" distB="0" distL="0" distR="0">
<wp:extent cx="$cx" cy="$cy"/><wp:docPr id="1" name="TechNext"/>
<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">
<pic:pic><pic:nvPicPr><pic:cNvPr id="1" name="TechNext"/><pic:cNvPicPr/></pic:nvPicPr>
<pic:blipFill><a:blip r:embed="rId1"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>
<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="$cx" cy="$cy"/></a:xfrm>
<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>
</pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>
</w:hdr>
"@

$FOOTER = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:ftr $NS>
<w:p><w:pPr><w:pBdr><w:top w:val="single" w:sz="4" w:space="6" w:color="DDDDDD"/></w:pBdr>
<w:spacing w:before="80" w:after="0"/></w:pPr>
<w:r><w:rPr><w:color w:val="$GREY"/><w:sz w:val="15"/></w:rPr><w:t xml:space="preserve">$(X $FOOT)</w:t></w:r></w:p>
</w:ftr>
"@

# ---------- build each document ----------
$made = 0
foreach ($d in $TEMPLATES) {

  $body = ''
  # entity block
  $body += Para $ENTITY @{bold=$true;sz=20;color=$INK;spacing='<w:spacing w:after="0"/>'}
  $body += Para $ADDR   @{sz=17;color=$GREY;spacing='<w:spacing w:after="0"/>'}
  $body += Para "UEN $UEN" @{sz=17;color=$GREY;rule=$true;spacing='<w:spacing w:after="240"/>'}
  # title
  $body += Para $d.title @{bold=$true;sz=30;color=$BLUE;spacing='<w:spacing w:after="200"/>'}

  $clause = 0
  foreach ($b in $d.blocks) {
    switch ($b.t) {
      'f'   { $body += FieldPara $b.k $b.v }
      'h'   { $body += Para $b.v @{bold=$true;caps=$true;sz=20;color=$BLUE;track=$true;spacing='<w:spacing w:before="320" w:after="140"/>'} }
      'p'   { $body += Para $b.v }
      'n'   { $clause++; $body += Para "$clause.   $($b.v)" @{indent=283} }
      't'   { $body += Tbl $b.rows }
      'sig' { $body += SigBlock $b.a $b.b }
    }
  }

  # closing caveat
  $body += Para 'Blank format. Replace every [bracketed] placeholder before issuing. Legal wording must be reviewed by qualified counsel.' @{sz=15;color=$GREY;spacing='<w:spacing w:before="360" w:after="0"/>'}

  $DOCUMENT = "<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?>`n<w:document $NS><w:body>$body$SECTPR</w:body></w:document>"

  $outPath = Join-Path $docs "technext-$($d.file).docx"
  if (Test-Path -LiteralPath $outPath) { Remove-Item -LiteralPath $outPath -Force }
  $zip = [System.IO.Compression.ZipFile]::Open($outPath, 'Create')
  try {
    function AddEntry($zip, [string]$name, [string]$content) {
      $e = $zip.CreateEntry($name)
      $s = $e.Open()
      $bytes = (New-Object System.Text.UTF8Encoding($false)).GetBytes($content)
      $s.Write($bytes, 0, $bytes.Length)
      $s.Close()
    }
    AddEntry $zip '[Content_Types].xml' $CT
    AddEntry $zip '_rels/.rels'         $RELS
    AddEntry $zip 'word/document.xml'   $DOCUMENT
    AddEntry $zip 'word/styles.xml'     $STYLES
    AddEntry $zip 'word/header1.xml'    $HEADER
    AddEntry $zip 'word/footer1.xml'    $FOOTER
    AddEntry $zip 'word/_rels/document.xml.rels' $DOCRELS
    AddEntry $zip 'word/_rels/header1.xml.rels'  $HDRRELS
    # logo bytes
    $e = $zip.CreateEntry('word/media/logo.png')
    $s = $e.Open()
    $lb = [System.IO.File]::ReadAllBytes($logo)
    $s.Write($lb, 0, $lb.Length)
    $s.Close()
  } finally { $zip.Dispose() }

  $made++
  Write-Output ("  docx technext-{0,-24} {1,6} bytes" -f "$($d.file).docx", (Get-Item $outPath).Length)
}
Write-Output ""
Write-Output "$made .docx templates written to docs\"
