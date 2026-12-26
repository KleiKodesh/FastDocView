$word = New-Object -ComObject Word.Application
"Word $($word.Version) is open; now it sleeps"
Start-Sleep 600
