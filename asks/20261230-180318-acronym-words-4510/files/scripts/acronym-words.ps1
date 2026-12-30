$ErrorActionPreference='Stop'
$w=New-Object -ComObject Word.Application
$w.Visible=$false
$q=[string][char]34
$gz=[string][char]0x05F4
$rif=[string][char]0x05E8+[char]0x05D9
$pe=[string][char]0x05E3
$sh=[string][char]0x05E9+[char]0x05DC+[char]0x05D5+[char]0x05DD
$geresh="'"
foreach($t in @(($sh+' '+$rif+$q+$pe+' '+$sh),($sh+' '+$rif+$gz+$pe+' '+$sh),($sh+', '+$sh+'.'),($sh+[char]0x05BE+$sh),($rif+$geresh+' '+$sh))){
  $d=$w.Documents.Add(); $d.Range().Text=$t
  for($i=0;$i -lt $t.Length;$i++){
    $r=$d.Range($i,$i); [void]$r.Expand(2)
    "$i -> $($r.Start)-$($r.End) [" + (($r.Text.ToCharArray()|%{'{0:X4}' -f [int]$_}) -join ' ') + ']'
  }
  '---'; $d.Close(0)
}
$w.Quit()
