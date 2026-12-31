# What Word 16 does in Find and Replace. Own hidden Word instance; nothing is saved.
$ErrorActionPreference = 'Stop'
$before = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id)
$word = New-Object -ComObject Word.Application
$new = @(Get-Process WINWORD | Where-Object { $_.Id -notin $before } | ForEach-Object Id)
if ($new.Count -ne 1) { throw "No separate Word process; nothing touched." }

function Show-Text($t) {
  -join ($t.ToCharArray() | ForEach-Object { $c = [int]$_; if ($c -ge 32 -and $c -lt 127) { "$_" } else { "<{0:X}>" -f $c } })
}
function Get-Doc($text) { $d = $word.Documents.Add(); $d.Content.Text = $text; $d }
# Every place $what is found: "start:found".
function Find-All($text, $what, $case = $false, $whole = $false, $wild = $false) {
  $d = Get-Doc $text; $r = $d.Content; $out = @()
  while ($out.Count -lt 40 -and $r.Find.Execute($what, $case, $whole, $wild, $false, $false, $true, 0)) {
    $out += "$($r.Start):$(Show-Text $r.Text)"
    if ($r.End -ge $d.Content.End) { break }
    $r.Collapse(0)
  }
  $d.Close([ref]0); "find '$(Show-Text $what)' case=$([int]$case) whole=$([int]$whole) wild=$([int]$wild) in '$(Show-Text $text)' -> $($out -join '  ')"
}
function Replace-All($text, $what, $with, $case = $false, $whole = $false, $wild = $false) {
  $d = Get-Doc $text
  $ok = $d.Content.Find.Execute($what, $case, $whole, $wild, $false, $false, $true, 0, $false, $with, 2)
  $got = $d.Content.Text; $d.Close([ref]0)
  "replace '$(Show-Text $what)' -> '$(Show-Text $with)' case=$([int]$case) in '$(Show-Text $text)' = '$(Show-Text $got)' found=$ok"
}
function Ch($n) { [string][char]$n }

try {
  $word.Visible = $false; $word.DisplayAlerts = 0
  "version $($word.Version)  smart quotes as you type: $($word.Options.AutoFormatAsYouTypeReplaceQuotes)  smart cut and paste: $($word.Options.SmartCutPaste)"

  '--- case and accents'
  Find-All 'ink Ink INK iNk' 'ink'
  Find-All 'ink Ink INK iNk' 'Ink' $true
  Find-All "$(Ch 233)t$(Ch 233) $(Ch 201)T$(Ch 201) ete" "$(Ch 233)t$(Ch 233)"
  Find-All "$(Ch 233)t$(Ch 233) ete" 'ete'

  '--- whole words'
  Find-All "ink inks ink's ink-well ink_1 ink2 2ink (ink) ink." 'ink' $false $true
  Find-All "don't stop" 'don' $false $true
  Find-All 'an ink pot' 'ink pot' $false $true
  Find-All 'sink pots' 'ink pot' $false $true

  '--- quotes, spaces, hyphens'
  Find-All "a 'x' $(Ch 8216)x$(Ch 8217)" "'x'"
  Find-All "a 'x' $(Ch 8216)x$(Ch 8217)" "$(Ch 8216)x$(Ch 8217)"
  Find-All "q `"x`" $(Ch 8220)x$(Ch 8221)" '"x"'
  Find-All "a b a$(Ch 160)b a  b" 'a b'
  Find-All "co-op co$(Ch 30)op co$(Ch 31)op coop" 'co-op'
  Find-All "co-op co$(Ch 30)op co$(Ch 31)op coop" 'coop'
  Find-All "a - b $(Ch 8211) c" '-'

  '--- special codes'
  Find-All "one`ttwo`rthree$(Ch 11)four$(Ch 12)five" '^t'
  Find-All "one`ttwo`rthree$(Ch 11)four$(Ch 12)five" '^p'
  Find-All "one`ttwo`rthree$(Ch 11)four$(Ch 12)five" 'two^pthree'
  Find-All "one`ttwo`rthree$(Ch 11)four$(Ch 12)five" '^l'
  Find-All "one`ttwo`rthree$(Ch 11)four$(Ch 12)five" '^m'
  Find-All "a^b a1b a b" '^^'
  Find-All "a1 b22 c" '^#'
  Find-All "a1 b22 c" '^$'
  Find-All "a b`tc" '^w'

  '--- overlapping and self-containing'
  Find-All 'aaaaa' 'aa'
  Replace-All 'aaaaa' 'aa' 'b'
  Replace-All 'a a' 'a' 'aa'

  '--- case of the replacement'
  Replace-All 'ink Ink INK iNk' 'ink' 'paint'
  Replace-All 'ink Ink INK iNk' 'ink' 'PaInt'
  Replace-All 'ink Ink INK iNk' 'INK' 'paint'
  Replace-All 'ink Ink INK iNk' 'Ink' 'paint'
  Replace-All 'ink Ink INK iNk' 'ink' 'paint' $true
  Replace-All 'ink pot Ink Pot INK POT' 'ink pot' 'red paint'
  Replace-All 'I a A' 'a' 'the'
  Replace-All 'I Saw' 'i' 'we'

  '--- replacement codes and deleting'
  Replace-All 'ink pot' 'ink' '<^&>'
  Replace-All 'a,b,c' ',' '^p'
  Replace-All 'a,b' ',' '^t'
  Replace-All 'a b' ' ' '^^'
  Replace-All 'the old ink pot' 'old' ''
  Replace-All 'say "x"' 'x' "it's `"y`""

  '--- formatting of the replacement: which letters keep bold'
  foreach ($bold in '0', '1', '3', '01', '123') {
    foreach ($with in 'xy', 'uvwxyz') {
      $d = Get-Doc 'abcd'
      foreach ($c in $bold.ToCharArray()) {
        [int]$i = "$c"; [int]$j = $i + 1
        $r = $d.Range([ref]$i, [ref]$j); $r.Bold = -1
      }
      $f = $d.Content.Find
      $null = $f.Execute('abcd', $false, $false, $false, $false, $false, $true, 0, $false, $with, 2)
      $mask = ''
      for ([int]$i = 0; $i -lt $with.Length; $i++) {
        [int]$j = $i + 1
        $r = $d.Range([ref]$i, [ref]$j)
        $mask += $(if ($r.Bold) { 'B' } else { '.' })
      }
      "bold at letters $($bold): -> $with $mask"
      $d.Close([ref]0)
    }
  }

  '--- paragraph formatting when a paragraph mark is replaced away'
  $d = Get-Doc "first`rsecond`rthird"
  $d.Paragraphs(1).Alignment = 1; $d.Paragraphs(2).Alignment = 2
  $null = $d.Content.Find.Execute('^psecond', $false, $false, $false, $false, $false, $true, 0, $false, ' second', 2)
  "joined: $(($d.Paragraphs | ForEach-Object { "$(Show-Text $_.Range.Text) align=$($_.Alignment)" }) -join ' | ')"
  $d.Close([ref]0)

  '--- undo after Replace All'
  $d = Get-Doc 'a a a'
  $null = $d.Content.Find.Execute('a', $false, $false, $false, $false, $false, $true, 0, $false, 'b', 2)
  $after = $d.Content.Text; $null = $d.Undo(); "after=$(Show-Text $after) one undo=$(Show-Text $d.Content.Text)"
  $d.Close([ref]0)

  '--- shortcuts (512 Ctrl, 256 Shift)'
  foreach ($k in @(@('Ctrl+F', 582), @('Ctrl+H', 584), @('Ctrl+G', 583), @('F5', 116), @('Shift+F4', 371), @('Ctrl+PageDown', 546), @('Ctrl+PageUp', 545))) {
    "$($k[0]): $($word.FindKey($k[1]).Command)"
  }
} finally { $word.Quit([ref]0); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($word) }
