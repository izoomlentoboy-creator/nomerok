$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [Text.Encoding]::UTF8
$env:NOMEROK_TEST = '1'
$bad = 0
function Check($name, $ok) { if ($ok) { "  да   $name" } else { "  НЕТ  $name"; $script:bad++ } }
function Run($file) { $o = cmd /c "`"$file`" <nul 2>&1" | Out-String; $script:code = $LASTEXITCODE; $o }
function Same($a, $b) { (Test-Path $a) -and (Get-FileHash $a).Hash -eq (Get-FileHash $b).Hash }
$word = 'HKCU:\Software\Microsoft\Office\16.0'
$dotm = (Resolve-Path 'docs/install/Nomerok.dotm').Path
$off = (Resolve-Path 'docs/install/uninstall-windows.cmd').Path

# Запускаем так же, как человек: папка из архива на «флешке», в пути русские буквы и пробелы
$stick = "$env:TEMP\Флешка моя"
Remove-Item $stick -Recurse -Force -ErrorAction SilentlyContinue
Add-Type -AssemblyName System.IO.Compression.FileSystem
[IO.Compression.ZipFile]::ExtractToDirectory((Resolve-Path 'docs/install/nomerok-windows.zip').Path, $stick, [Text.Encoding]::UTF8)
$cmd = "$stick\Номерок для Windows\УСТАНОВИТЬ.cmd"
$src = "$stick\Номерок для Windows\Nomerok.dotm"
Check 'в архиве установщик и шаблон' ((Test-Path $cmd) -and (Same $src $dotm))
$dst = "$env:APPDATA\Microsoft\Word\STARTUP\Nomerok.dotm"

'1. Обычная установка'
Set-Content $src -Stream Zone.Identifier -Value "[ZoneTransfer]`r`nZoneId=3"
New-Item -Force "$word\WEF\Developer" | Out-Null
Set-ItemProperty "$word\WEF\Developer" '7c39df68-488b-42bb-999b-27db6df517c5' 'x'
New-Item -ItemType Directory -Force "$env:LOCALAPPDATA\Nomerok" | Out-Null
Set-Content "$env:LOCALAPPDATA\Nomerok\manifest.xml" 'x'
$o = Run $cmd; $o
Check 'код 0' ($code -eq 0)
Check 'написано УСТАНОВЛЕНО' ($o -match '(?<!НЕ )УСТАНОВЛЕНО\.')
Check 'шаблон на месте, байт в байт' (Same $dst $dotm)
Check 'пометки «из интернета» нет' (-not (Get-Item $dst -Stream Zone.Identifier -ErrorAction SilentlyContinue))
Check 'защищён от записи' ((Get-Item $dst).IsReadOnly)
Check 'прежняя надстройка убрана' (-not (Get-ItemProperty "$word\WEF\Developer").'7c39df68-488b-42bb-999b-27db6df517c5' -and -not (Test-Path "$env:LOCALAPPDATA\Nomerok"))
Check 'нет ошибок cmd' ($o -notmatch 'is not recognized|cannot find|unexpected|syntax')

'2. Повторная установка поверх старой'
Set-ItemProperty $dst IsReadOnly $false
Set-Content $dst 'старое'
Set-ItemProperty $dst IsReadOnly $true
$o = Run $cmd
Check 'обновлено' ($code -eq 0 -and (Same $dst $dotm))

'3. Файл занят открытым Word: установщик ждёт, потом флешку вынимают'
Set-ItemProperty $dst IsReadOnly $false
Set-Content $dst 'старое'
Copy-Item "$env:SystemRoot\System32\PING.EXE" "$env:TEMP\WINWORD.EXE"
$w = Start-Process "$env:TEMP\WINWORD.EXE" '-n 40 127.0.0.1' -PassThru -WindowStyle Hidden
$hold = Start-Job { $f = [IO.File]::Open($args[0], 'Open', 'Read', 'Read'); Set-Content $args[1] 'x'; Start-Sleep 6; $f.Close() } -ArgumentList $dst, "$env:TEMP\held"
while (-not (Test-Path "$env:TEMP\held")) { Start-Sleep -Milliseconds 100 }
$o = Run $cmd; $o
Check 'просит закрыть Word один раз' ([regex]::Matches($o, 'закройте Word\.').Count -eq 1)
Check 'дождался и установил' ($code -eq 0 -and (Same $dst $dotm))
Check 'просит открыть Word снова' ($o -match 'Закройте Word и откройте снова')
Stop-Process -Id $w.Id -ErrorAction SilentlyContinue

'4. Русское имя пользователя, папки Word ещё нет'
$was = $env:APPDATA
$env:APPDATA = "$env:TEMP\Мария О'Нил (дом)"
$o = Run $cmd; $o
Check 'установлено' ($code -eq 0 -and (Same "$env:APPDATA\Microsoft\Word\STARTUP\Nomerok.dotm" $dotm))
$o = Run $off; $o
Check 'удалено' (-not (Test-Path "$env:APPDATA\Microsoft\Word\STARTUP\Nomerok.dotm") -and $o -match 'удалён')
$env:APPDATA = $was

'5. В Word указана своя папка автозагрузки'
New-Item -Force "$word\Word\Options" | Out-Null
New-ItemProperty "$word\Word\Options" 'STARTUP-PATH' -PropertyType ExpandString -Value '%TEMP%\Моя автозагрузка\' | Out-Null
$o = Run $cmd; $o
Check 'шаблон и там' ($code -eq 0 -and (Same "$env:TEMP\Моя автозагрузка\Nomerok.dotm" $dotm) -and (Same $dst $dotm))
Remove-ItemProperty "$word\Word\Options" 'STARTUP-PATH'

'6. Папка недоступна для записи'
Set-Content "$env:TEMP\файл" 'x'
$env:APPDATA = "$env:TEMP\файл"
$o = Run $cmd; $o
Check 'написано НЕ УСТАНОВЛЕНО, код 1' ($code -eq 1 -and $o -match 'НЕ УСТАНОВЛЕНО: Windows')
$env:APPDATA = $was

'7. Скопирован только установщик'
New-Item -ItemType Directory -Force "$env:TEMP\один" | Out-Null
Copy-Item $cmd "$env:TEMP\один\УСТАНОВИТЬ.cmd"
$o = Run "$env:TEMP\один\УСТАНОВИТЬ.cmd"; $o
Check 'просит папку целиком, код 1' ($code -eq 1 -and $o -match 'целиком')

'8. Флешку вынули сразу после «УСТАНОВЛЕНО»'
$env:NOMEROK_TEST = ''
$i = New-Object Diagnostics.ProcessStartInfo 'cmd.exe', "/c `"`"$cmd`"`""
$i.UseShellExecute = $false; $i.RedirectStandardInput = $true; $i.RedirectStandardOutput = $true; $i.RedirectStandardError = $true
$i.StandardOutputEncoding = [Text.Encoding]::UTF8
$p = [Diagnostics.Process]::Start($i)
while (($line = $p.StandardOutput.ReadLine()) -ne $null) { if ($line -match 'УСТАНОВЛЕНО') { break } }
Start-Sleep 2
Remove-Item $stick -Recurse -Force
$p.StandardInput.WriteLine()
$rest = $p.StandardOutput.ReadToEnd() + $p.StandardError.ReadToEnd(); $p.WaitForExit(); $rest
Check 'закончил без ошибок' ($p.ExitCode -eq 0 -and $rest -match 'Откройте Word' -and $rest -notmatch 'cannot be found')

if ($bad) { "Не прошло: $bad"; exit 1 }
'Всё прошло'
exit 0
