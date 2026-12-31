# What Word 16 flags as misspelled and what it writes to the file. Own hidden Word
# instance; the test document is saved to the folder given as the first argument.
# Nothing is added to a dictionary.
param([Parameter(Mandatory = $true)][string]$Out)
$ErrorActionPreference = 'Stop'
$before = @(Get-Process WINWORD -ErrorAction SilentlyContinue | ForEach-Object Id)
$word = New-Object -ComObject Word.Application
$new = @(Get-Process WINWORD | Where-Object { $_.Id -notin $before } | ForEach-Object Id)
if ($new.Count -ne 1) { throw "No separate Word process; nothing touched." }
try {
  $word.Visible = $false; $word.DisplayAlerts = 0
  $o = $word.Options
  "check as you type $($o.CheckSpellingAsYouType); ignore uppercase $($o.IgnoreUppercase); ignore with numbers $($o.IgnoreMixedDigits); ignore addresses $($o.IgnoreInternetAndFileAddresses)"
  $d = $word.Documents.Add()
  $cases = 'speling', 'NASAX', 'abc123', 'www.exampel.com', 'someone@exampel.com', 'the the cat', 'i am here', 'Ths starts', "dosn't", 'mixedCASEword', 'e-mial', 'helloo,world'
  $d.Content.Text = $cases -join "`r"
  $d.Content.LanguageID = 1033
  foreach ($i in 1..$cases.Count) {
    $r = $d.Paragraphs($i).Range
    $found = @($r.SpellingErrors | ForEach-Object { $_.Text })
    "[$($cases[$i-1])] -> $(if ($found) { $found -join ' / ' } else { '(nothing)' })"
  }
  $s = $word.GetSpellingSuggestions('speling')
  "suggestions for speling: " + (($s | ForEach-Object { $_.Name }) -join ', ')
  $p = [object]"$Out\spell.docx"; $f = [object]16; $d.SaveAs2([ref]$p, [ref]$f)
  $d.Close([ref]0)
} finally {
  $word.Quit([ref]0)
  [void][Runtime.InteropServices.Marshal]::ReleaseComObject($word)
}
