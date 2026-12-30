$ErrorActionPreference='Stop'
Add-Type -ReferencedAssemblies Microsoft.CSharp,System.Core -TypeDefinition @'

namespace NakdanTaskPane.Core
{
    public static class HebrewWordRange
    {
        private const string DoubleQuotes = "\"\u05F4\u201C\u201D\u201E";
        private const string Quotes = DoubleQuotes + "'\u05F3\u2018\u2019";
        private const string Maqaf = "\u05BE";
        private static readonly string WordCharacters = Characters('\u05D0', '\u05EA') + Characters('\u05EF', '\u05F2') + Characters('\u0591', '\u05BD')
            + "\u05BF\u05C1\u05C2\u05C4\u05C5\u05C7" + Quotes + Maqaf;

        private static string Characters(char first, char last)
        {
            var text = new System.Text.StringBuilder();
            for (char c = first; c <= last; c++) text.Append(c);
            return text.ToString();
        }
        public static dynamic At(dynamic range)
        {
            dynamic word = range.Duplicate;
            word.Expand(2);
            // to the unit's first and last characters of a word, then on from there to both ends of the whole word
            string text = word.Text ?? string.Empty;
            int lead = 0, trail = 0;
            while (lead < text.Length && WordCharacters.IndexOf(text[lead]) < 0) lead++;
            if (lead == text.Length) return null;
            while (WordCharacters.IndexOf(text[text.Length - 1 - trail]) < 0) trail++;
            word.SetRange(word.Start + lead, word.End - trail);
            word.MoveStartWhile(WordCharacters, -0x3FFFFFFF);
            word.MoveEndWhile(WordCharacters, 0x3FFFFFFF);

            bool hasLetter = false;
            foreach (char c in word.Text ?? string.Empty)
            {
                if (WordCharacters.IndexOf(c) < 0) return null;
                if (c >= '\u05D0' && c <= '\u05EA') hasLetter = true;
            }
            if (!hasLetter) return null;
            word.MoveStartWhile(Quotes + Maqaf, 0x3FFFFFFF);
            word.MoveEndWhile(DoubleQuotes + Maqaf, -0x3FFFFFFF);      // a geresh at the end is the word's own
            return word;
        }
        public static dynamic Adjacent(dynamic range, bool forward)
        {
            dynamic from = At(range) ?? range;
            int start = from.Start, end = from.End;
            dynamic unit = range.Duplicate;
            for (int i = 0; i < 20; i++)
            {
                unit = forward ? unit.Next(2, 1) : unit.Previous(2, 1);
                if (unit == null) return null;
                if (forward ? unit.Start < end : unit.End > start) continue;      // still in the word we stand on
                foreach (char c in unit.Text ?? string.Empty)
                {
                    if (!char.IsLetter(c)) continue;
                    dynamic whole = At(unit);
                    if (whole != null) return whole;
                    unit.MoveEndWhile(" \u00A0", -0x3FFFFFFF);
                    return unit;
                }
            }
            return null;
        }
    }
}

'@
$w=New-Object -ComObject Word.Application
$w.Visible=$false
function U($s){ [regex]::Unescape($s) }
function Hex($s){ (($s.ToCharArray()|%{ $n=[int]$_; if($n -ge 0x5D0 -and $n -le 0x5EA){[char]($n-0x5D0+97)} elseif($n -lt 128){$_} else {'<{0:X4}>' -f $n} }) -join '') }
$H=[NakdanTaskPane.Core.HebrewWordRange]
$rif='\u05E8\u05D9'; $pe='\u05E3'; $sh='\u05E9\u05DC\u05D5\u05DD'
$rifm='\u05E8\u05B4\u05D9'
foreach($t in @("$sh $rif`"$pe $sh","$sh $rif\u05F4$pe, $sh","$sh $rif\u201D$pe. $sh","$sh $rifm`"$pe $sh","$sh, `"$sh $sh`".","$sh\u05BE$sh $sh","$sh-$sh","$rif' $sh","abc $sh","($rif`"$pe) $sh")){
  $t=U $t; $d=$w.Documents.Add(); $d.Range().Text=$t
  "TEXT "+(Hex $t)
  $last=''
  for($i=0;$i -le $t.Length;$i++){
    $r=$H::At($d.Range($i,$i)); $x= if($r -eq $null){'null'}else{"$($r.Start)-$($r.End) "+(Hex $r.Text)}
    if($x -ne $last){"  at $i : $x"; $last=$x}
  }
  $r=$d.Range(0,0); $line='  forward:'; $n=0
  while($n -lt 8 -and ($r=$H::Adjacent($r,$true)) -ne $null){ $line+=' ['+(Hex $r.Text)+']'; $n++ }; $line
  $r=$d.Range($t.Length,$t.Length); $line='  back:'; $n=0
  while($n -lt 8 -and ($r=$H::Adjacent($r,$false)) -ne $null){ $line+=' ['+(Hex $r.Text)+']'; $n++ }; $line
  $d.Close(0)
}
# as the pane does: choose an option four times
$t=U "$sh $rif`"$pe $sh"; $d=$w.Documents.Add(); $d.Range().Text=$t
for($k=0;$k -lt 4;$k++){ $r=$H::At($d.Range(5,5)); $r.Text=(U ($rifm+'"'+$pe)); $n=$H::Adjacent($r,$true); "chosen: "+(Hex $d.Range().Text)+' next ['+(Hex $n.Text)+']' }
$r=$H::At($d.Range(0,9)); "two words: "+($r -eq $null)
$d.Close(0); $w.Quit()
