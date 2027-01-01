# Every command Word has on a key, and the options that change what typing and selecting do.
# Reads only: nothing in Word's settings is changed.
$ErrorActionPreference = 'Stop'
$before = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id)
$word = New-Object -ComObject Word.Application
$new = @(Get-Process WINWORD | Where-Object { $_.Id -notin $before } | ForEach-Object Id)
if ($new.Count -ne 1) { throw "No separate Word process was started; nothing was touched." }
try {
  $d = $word.Documents.Add()
  $keys = @(8, 9, 13, 27, 32) + (33..40) + @(45, 46) + (48..57) + (65..90) + (112..123) + (186..192) + (219..222)
  $mods = [ordered]@{ '' = 0; 'Ctrl+' = 512; 'Shift+' = 256; 'Ctrl+Shift+' = 768; 'Alt+' = 1024; 'Ctrl+Alt+' = 1536; 'Alt+Shift+' = 1280 }
  "--- keys"
  foreach ($m in $mods.Keys) {
    foreach ($k in $keys) {
      try { $b = $word.FindKey($mods[$m] + $k); $c = $b.Command; if ($c) { "{0}`t{1}" -f $b.KeyString, $c } } catch {}
    }
  }
  "--- options"
  foreach ($n in 'AutoFormatAsYouTypeReplaceQuotes', 'AutoFormatAsYouTypeReplaceSymbols', 'AutoFormatAsYouTypeReplaceOrdinals', 'AutoFormatAsYouTypeReplaceFractions', 'AutoFormatAsYouTypeReplaceHyperlinks', 'AutoFormatAsYouTypeApplyBulletedLists', 'AutoFormatAsYouTypeApplyNumberedLists', 'AutoFormatAsYouTypeApplyBorders', 'AutoFormatAsYouTypeApplyHeadings', 'AutoFormatAsYouTypeApplyTables', 'AutoFormatAsYouTypeFormatListItemBeginning', 'Overtype', 'INSKeyForOvertype', 'ReplaceSelection', 'AllowDragAndDrop', 'AutoWordSelection', 'SmartCutPaste', 'SmartParaSelection', 'CtrlClickHyperlinkToOpen') {
    try { "  $n = $($word.Options.$n)" } catch { "  $n ?" }
  }
  "--- autocorrect"
  $a = $word.AutoCorrect
  foreach ($n in 'ReplaceText', 'CorrectSentenceCaps', 'CorrectDays', 'CorrectInitialCaps', 'CorrectCapsLock', 'CorrectTableCells') { "  $n = $($a.$n)" }
  "  entries: $($a.Entries.Count)"
  foreach ($e in '(c)', '(r)', '(tm)', '...', '-->', '<--', '==>', '<==', '<=>', ':)', ':(', ':|', 'teh', 'adn', 'dont', 'i', 'recieve', 'seperate') {
    try { $x = $a.Entries.Item($e); "  [$e] -> $(($x.Value.ToCharArray() | ForEach-Object { 'U+{0:X4}' -f [int]$_ }) -join ' ')" } catch {}
  }
  $d.Close([ref]0)
} finally { $word.Quit([ref]0); [Runtime.InteropServices.Marshal]::ReleaseComObject($word) | Out-Null }
