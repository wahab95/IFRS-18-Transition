param([string]$In, [string]$Out, [string]$Pdf)
$ErrorActionPreference = 'Stop'
trap { "ERR: $($_.Exception.Message) @ $($_.InvocationInfo.ScriptLineNumber): $($_.InvocationInfo.Line.Trim())"; if($doc){$doc.Close(0)}; if($word){$word.Quit()}; break }
$lines = Get-Content -LiteralPath $In -Encoding UTF8

$word = New-Object -ComObject Word.Application
$word.Visible = $false
$word.DisplayAlerts = 0
$doc = $word.Documents.Add()
$sel = $word.Selection

# Page setup: A4, 2.54 cm margins
$ps = $doc.PageSetup
$ps.PaperSize = 7          # wdPaperA4
$ps.TopMargin = 72; $ps.BottomMargin = 72; $ps.LeftMargin = 72; $ps.RightMargin = 72

# Base styles
$normal = $doc.Styles.Item(-1)
$normal.Font.Name = 'Calibri'; $normal.Font.Size = 11
$normal.ParagraphFormat.SpaceAfter = 6; $normal.ParagraphFormat.SpaceBefore = 0
$normal.ParagraphFormat.LineSpacingRule = 0
foreach ($id in -2, -3, -63) {
  $s = $doc.Styles.Item($id); $s.Font.Name = 'Calibri'; $s.Font.Color = 0x5A3A1F
  $s.ParagraphFormat.KeepWithNext = $true
}
$doc.Styles.Item(-63).Font.Size = 20; $doc.Styles.Item(-63).Font.Bold = $true
$doc.Styles.Item(-2).Font.Size = 15; $doc.Styles.Item(-2).ParagraphFormat.SpaceBefore = 18; $doc.Styles.Item(-2).ParagraphFormat.SpaceAfter = 6
$doc.Styles.Item(-3).Font.Size = 12.5; $doc.Styles.Item(-3).ParagraphFormat.SpaceBefore = 12; $doc.Styles.Item(-3).ParagraphFormat.SpaceAfter = 4

function Get-Segments([string]$text) {
  # returns list of @{t=; b=; i=; c=}
  $segs = New-Object System.Collections.ArrayList
  $rx = [regex]'(\*\*.+?\*\*|`[^`]+`|(?<![\w*])\*[^*\s][^*]*?\*(?![\w*]))'
  $pos = 0
  foreach ($m in $rx.Matches($text)) {
    if ($m.Index -gt $pos) { [void]$segs.Add(@{t=$text.Substring($pos, $m.Index - $pos); b=$false; i=$false; c=$false}) }
    $v = $m.Value
    if ($v.StartsWith('**')) {
      $inner = $v.Substring(2, $v.Length - 4)
      foreach ($s2 in (Get-Segments $inner)) { $s2.b = $true; [void]$segs.Add($s2) }
    } elseif ($v.StartsWith('`')) {
      [void]$segs.Add(@{t=$v.Substring(1, $v.Length - 2); b=$false; i=$false; c=$true})
    } else {
      [void]$segs.Add(@{t=$v.Substring(1, $v.Length - 2); b=$false; i=$true; c=$false})
    }
    $pos = $m.Index + $m.Length
  }
  if ($pos -lt $text.Length) { [void]$segs.Add(@{t=$text.Substring($pos); b=$false; i=$false; c=$false}) }
  return ,$segs
}

function Write-Inline([string]$text) {
  foreach ($s in (Get-Segments $text)) {
    $sel.Font.Bold = [int]$s.b; $sel.Font.Italic = [int]$s.i
    if ($s.c) { $sel.Font.Name = 'Consolas' } else { $sel.Font.Name = 'Calibri' }
    $sel.TypeText($s.t)
  }
  $sel.Font.Bold = 0; $sel.Font.Italic = 0; $sel.Font.Name = 'Calibri'
}

function New-Para([int]$styleId, [string]$text, [double]$left = -1, [double]$first = 0, [bool]$quote = $false) {
  $sel.Style = $doc.Styles.Item($styleId)
  if ($left -ge 0) { $sel.ParagraphFormat.LeftIndent = $left; $sel.ParagraphFormat.FirstLineIndent = $first }
  if ($quote) {
    $sel.ParagraphFormat.Shading.BackgroundPatternColor = 0xF3EFEA
    $sel.ParagraphFormat.SpaceAfter = 3
  }
  Write-Inline $text
  $sel.TypeParagraph()
  $sel.Style = $doc.Styles.Item(-1)
  $sel.ParagraphFormat.Shading.BackgroundPatternColor = -16777216
  $sel.ParagraphFormat.LeftIndent = 0; $sel.ParagraphFormat.FirstLineIndent = 0
}

function Set-CellText($cell, [string]$text, [bool]$header) {
  $rng = $cell.Range
  $segs = Get-Segments $text
  $plain = ($segs | ForEach-Object { $_.t }) -join ''
  $rng.Text = $plain
  $rng = $cell.Range
  $rng.Font.Size = 9.5
  if ($header) { $rng.Font.Bold = 1 }
  $start = $rng.Start
  foreach ($s in $segs) {
    $len = $s.t.Length
    if ($len -gt 0 -and ($s.b -or $s.i -or $s.c)) {
      $r2 = $doc.Range($start, $start + $len)
      if ($s.b) { $r2.Font.Bold = 1 }
      if ($s.i) { $r2.Font.Italic = 1 }
      if ($s.c) { $r2.Font.Name = 'Consolas' }
    }
    $start += $len
  }
}

function Split-Row([string]$line) {
  $t = $line.Trim()
  if ($t.StartsWith('|')) { $t = $t.Substring(1) }
  if ($t.EndsWith('|')) { $t = $t.Substring(0, $t.Length - 1) }
  return ,($t -split '\|' | ForEach-Object { $_.Trim() })
}

function Add-Table($rows) {
  $header = Split-Row $rows[0]
  $body = @(); for ($k = 2; $k -lt $rows.Count; $k++) { $body += ,(Split-Row $rows[$k]) }
  $nr = 1 + $body.Count; $nc = $header.Count
  $tbl = $doc.Tables.Add($sel.Range, $nr, $nc)
  $tbl.Borders.Enable = 1
  $tbl.Range.ParagraphFormat.SpaceAfter = 0
  $tbl.Range.ParagraphFormat.SpaceBefore = 0
  $tbl.TopPadding = 1.5; $tbl.BottomPadding = 1.5
  for ($c = 1; $c -le $nc; $c++) { Set-CellText $tbl.Cell(1, $c) $header[$c - 1] $true }
  $tbl.Rows.Item(1).Shading.BackgroundPatternColor = 0xE9E1D9
  $tbl.Rows.Item(1).HeadingFormat = -1
  for ($r = 0; $r -lt $body.Count; $r++) {
    for ($c = 1; $c -le $nc; $c++) {
      $txt = ''; if ($c - 1 -lt $body[$r].Count) { $txt = $body[$r][$c - 1] }
      Set-CellText $tbl.Cell($r + 2, $c) $txt $false
    }
  }
  $tbl.AllowAutoFit = $true
  $tbl.AutoFitBehavior(1)   # fit content
  $tbl.AutoFitBehavior(2)   # fit window
  $sel.EndKey(6) | Out-Null
  $sel.TypeParagraph()
}

$i = 0
while ($i -lt $lines.Count) {
  $line = $lines[$i]
  $t = $line.Trim()
  if ($t -eq '' -or $t -eq '---') { $i++; continue }
  if ($t.StartsWith('|')) {
    $rows = @()
    while ($i -lt $lines.Count -and $lines[$i].Trim().StartsWith('|')) { $rows += $lines[$i]; $i++ }
    Add-Table $rows
    continue
  }
  if ($line.StartsWith('# ')) { New-Para -63 $line.Substring(2); $i++; continue }
  if ($line.StartsWith('## ')) { New-Para -2 $line.Substring(3); $i++; continue }
  if ($line.StartsWith('### ')) { New-Para -3 $line.Substring(4); $i++; continue }
  if ($t.StartsWith('>')) {
    $q = $t.Substring(1).Trim()
    if ($q -ne '') {
      if ($q -match '^\d+\.\s') { New-Para -1 $q 30 -14 $true } else { New-Para -1 $q 12 0 $true }
    }
    $i++; continue
  }
  $indent = $line.Length - $line.TrimStart().Length
  if ($t -match '^[-*]\s+(.*)$') {
    if ($indent -ge 2) { New-Para -55 $Matches[1] } else { New-Para -49 $Matches[1] }
    $i++; continue
  }
  if ($t -match '^(\d+)\.\s+(.*)$') {
    if ($indent -ge 2) { New-Para -1 ($Matches[1] + ".`t" + $Matches[2]) 54 -18 } else { New-Para -1 ($Matches[1] + ".`t" + $Matches[2]) 18 -18 }
    $i++; continue
  }
  New-Para -1 $t
  $i++
}

# Footer page numbers
$doc.Sections.Item(1).Footers.Item(1).PageNumbers.Add(1, $true) | Out-Null


$doc.SaveAs2($Out, 16)
if ($Pdf) { $doc.SaveAs2($Pdf, 17) }
$pages = $doc.ComputeStatistics(2)
$tables = $doc.Tables.Count
$doc.Close(0)
$word.Quit()
"Pages: $pages  Tables: $tables"


