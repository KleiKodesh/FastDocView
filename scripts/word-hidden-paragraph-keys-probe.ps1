# What do keys do beside paragraphs hidden whole (text and mark w:vanish), hidden text not shown (SHOWN: shown)? alfa, hidone + hidtwo, beta: each key and then the letter Q; told is every paragraph, `~` one whose mark is hidden, {} hidden text.
# Ask: scripts/ask-word.sh scripts/word-hidden-paragraph-keys-probe.ps1 --out <folder>
$ErrorActionPreference = 'Stop'
. "$PSScriptRoot/word-probe-cases.ps1"
$cases = @(
  @('Backspace at the start of beta', 4, 0, 'back'), @('Delete at the end of alfa', 1, 4, 'del'), @('right from the end of alfa', 1, 4, 'right'), @('left from the start of beta', 4, 0, 'left'),
  @('down from alfa', 1, 2, 'down'), @('up from beta', 4, 2, 'up'), @('a letter at the start of beta', 4, 0, ''), @('a letter at the end of alfa', 1, 4, ''), @('Enter at the start of beta', 4, 0, 'enter'),
  @('Backspace twice at the start of beta', 4, 0, 'back2'), @('Delete twice at the end of alfa', 1, 4, 'del2'),
  @('a letter over them, from alfa to beta', 1, 2, 'over'),
  @('SHOWN Backspace at the start of beta', 4, 0, 'back', $true), @('SHOWN Delete at the end of alfa', 1, 4, 'del', $true))
foreach ($case in $cases) {
  Invoke-WordCase $case[0] {
    $doc = $script:word.Documents.Add()
    try {
      $doc.Content.Text = "alfa`rhidone`rhidtwo`rbeta"
      # (by places in the text: the paragraphs are counted otherwise while hidden ones are not shown)
      $view = $doc.ActiveWindow.View; $view.Type = 3; $view.ShowAll = $false; $view.ShowHiddenText = $true
      $doc.Range(5, 19).Font.Hidden = $true
      $view.ShowHiddenText = [bool]$case[4]
      $script:word.Options.ReplaceSelection = $true
      $start = @(0, 0, 5, 12, 19)[$case[1]] + $case[2]
      $s = $script:word.Selection; $s.SetRange($start, $start)
      switch ($case[3]) {
        'back' { $s.TypeBackspace() } 'back2' { $s.TypeBackspace(); $s.TypeBackspace() } 'del' { $null = $s.Delete(1, 1) } 'del2' { $null = $s.Delete(1, 1); $null = $s.Delete(1, 1) }
        'right' { $null = $s.MoveRight(1, 1) } 'left' { $null = $s.MoveLeft(1, 1) } 'down' { $null = $s.MoveDown(5, 1) } 'up' { $null = $s.MoveUp(5, 1) } 'enter' { $s.TypeParagraph() } 'over' { $s.SetRange($start, 21) }
      }
      $tell = {
        $shown = $view.ShowHiddenText; $view.ShowHiddenText = $true
      $told = foreach ($p in $doc.Paragraphs) {
        $text = ''; foreach ($c in $p.Range.Characters) { $t = $c.Text; if ($t -eq "`r") { continue }; if ($c.Font.Hidden) { $text += "{$t}" } else { $text += $t } }
        $mark = if ($p.Range.Characters.Last.Font.Hidden) { '~' } else { '' }
        "$mark$text"
      }
        $view.ShowHiddenText = $shown
        ($told -join ' | ').Replace('}{', '')
      }
      $after = & $tell
      $s.TypeText('Q')
      "TOLD $($case[0]): $after  THEN Q: $(& $tell)"
      if ($case[3] -in 'back', 'del') { $null = $doc.Undo(2); "TOLD $($case[0]), undone: $(& $tell)" }
    } finally { $doc.Close(0) }
  }
}
Complete-WordCases
