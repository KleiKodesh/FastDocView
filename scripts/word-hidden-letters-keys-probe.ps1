# What do Delete and Backspace take beside hidden LETTERS in a line, hidden text not shown? ab{hid}cd: each key at the place, then the letter Q; told is the paragraph, {} hidden text. Styled: a paragraph hidden by its style alone joined by Delete.
# Ask: scripts/ask-word.sh scripts/word-hidden-letters-keys-probe.ps1 --out <folder>
$ErrorActionPreference = 'Stop'
. "$PSScriptRoot/word-probe-cases.ps1"
function Show-Letters($doc) {
  $view = $doc.ActiveWindow.View; $shown = $view.ShowHiddenText; $view.ShowHiddenText = $true
  $text = ''; foreach ($c in $doc.Content.Characters) { $t = if ($c.Text -eq "`r") { '|' } else { $c.Text }; if ($c.Font.Hidden) { $text += "{$t}" } else { $text += $t } }
  $view.ShowHiddenText = $shown
  $text.Replace('}{', '')
}
foreach ($case in @(@('Delete before hidden letters', 2, 'del', 1), @('Delete twice before them', 2, 'del', 2), @('Backspace after hidden letters', 5, 'back', 1), @('Backspace twice after them', 5, 'back', 2), @('a letter before them', 2, '', 0), @('a letter after them', 5, '', 0))) {
  Invoke-WordCase $case[0] {
    $doc = $script:word.Documents.Add()
    try {
      $doc.Content.Text = 'abhidcd'; $view = $doc.ActiveWindow.View; $view.Type = 3; $view.ShowAll = $false; $view.ShowHiddenText = $true
      $doc.Range(2, 5).Font.Hidden = $true; $view.ShowHiddenText = $false
      $s = $script:word.Selection; $s.SetRange($case[1], $case[1])
      for ($i = 0; $i -lt $case[3]; $i++) { if ($case[2] -eq 'del') { $null = $s.Delete(1, 1) } else { $s.TypeBackspace() } }
      $after = Show-Letters $doc; $s.TypeText('Q'); "TOLD $($case[0]): $after  THEN Q: $(Show-Letters $doc)"
    } finally { $doc.Close(0) }
  }
}
Invoke-WordCase 'styled' {
  $doc = $script:word.Documents.Add()
  try {
    $style = $doc.Styles.Add('HiddenTop', 1); $style.Font.Hidden = $true
    $doc.Content.Text = "alfa`rhidone`rbeta"; $view = $doc.ActiveWindow.View; $view.Type = 3; $view.ShowAll = $false; $view.ShowHiddenText = $true
    $doc.Range(5, 11).ParagraphFormat.Style = 'HiddenTop'; $view.ShowHiddenText = $false
    $before = Show-Letters $doc; $s = $script:word.Selection; $s.SetRange(4, 4); $null = $s.Delete(1, 1); $after = Show-Letters $doc; $s.TypeText('Q')
    $view.ShowHiddenText = $true
    "TOLD Delete before one hidden by its style: $before TO $after THEN Q: $(Show-Letters $doc), style $($doc.Paragraphs(1).Style.NameLocal)"
  } finally { $doc.Close(0) }
}
Complete-WordCases
