$ErrorActionPreference = 'Stop'
[Console]::OutputEncoding = [Text.Encoding]::UTF8
$cmd = (Resolve-Path 'docs/install/install-windows.cmd').Path
$off = (Resolve-Path 'docs/install/uninstall-windows.cmd').Path
$key = 'HKCU:\Software\Microsoft\Office\16.0\WEF\Developer'
$text = [IO.File]::ReadAllText($cmd)
$id = [regex]::Match($text, '/v "([0-9a-f-]{36})"').Groups[1].Value
$site = [regex]::Match($text, 'SITE=(https://[^"]+)').Groups[1].Value
$env:NOMEROK_TEST = '1'
$bad = 0
function Check($name, $ok) { if ($ok) { "  да   $name" } else { "  НЕТ  $name"; $script:bad++ } }
function Run($file) { $o = cmd /c "`"$file`" <nul 2>&1" | Out-String; $script:code = $LASTEXITCODE; $o }
# Запускаем так же, как человек: копия на «флешке», русское имя с пробелами
$stick = "$env:TEMP\Флешка моя"
New-Item -ItemType Directory -Force $stick | Out-Null
$src = $cmd
$cmd = "$stick\Номерок для Windows.cmd"
Copy-Item $src $cmd
function Same($file) {
  $flat = { param($f) $x = New-Object Xml; $x.Load($f); $x.OuterXml }
  (& $flat $file) -ceq (& $flat (Resolve-Path 'docs/manifest.xml').Path)
}
function Value() { (Get-ItemProperty $key -ErrorAction SilentlyContinue).$id }

# Страница публикуется с задержкой: ждём пробный документ
$want = (Get-Item 'docs/install/start.docx').Length
for ($i = 0; $i -lt 40; $i++) {
  try { if ((Invoke-WebRequest -UseBasicParsing "$site/install/start.docx?$i").RawContentLength -eq $want) { break } } catch { }
  Start-Sleep 10
}

'1. Обычная установка'
$o = Run $cmd; $o
$dir = "$env:LOCALAPPDATA\Nomerok"
Check 'код 0' ($code -eq 0)
Check 'написано УСТАНОВЛЕНО' ($o -match '(?<!НЕ )УСТАНОВЛЕНО\.')
Check 'запись в реестре ведёт на файл' ((Value) -eq "$dir\manifest.xml" -and (Test-Path "$dir\manifest.xml"))
Check 'манифест совпадает' (Same "$dir\manifest.xml")
Check 'пробный документ скачан' ((Get-Item "$dir\Nomerok.docx" -ErrorAction SilentlyContinue).Length -eq $want)
Check 'нет ошибок cmd' ($o -notmatch 'is not recognized|cannot find|unexpected')

'2. Удаление'
$o = Run $off; $o
Check 'записи нет' (-not (Value))
Check 'папки нет' (-not (Test-Path $dir))

'3. Русское имя пользователя'
$was = $env:LOCALAPPDATA
$env:LOCALAPPDATA = "$env:TEMP\Мария О'Нил"
$o = Run $cmd
Check 'установлено' ($code -eq 0 -and (Value) -eq "$env:LOCALAPPDATA\Nomerok\manifest.xml")
Check 'файлы на месте' ((Test-Path "$env:LOCALAPPDATA\Nomerok\manifest.xml") -and (Test-Path "$env:LOCALAPPDATA\Nomerok\Nomerok.docx"))
$o = Run $off
Check 'удалено' (-not (Value) -and -not (Test-Path "$env:LOCALAPPDATA\Nomerok"))
$env:LOCALAPPDATA = $was

'4. Word открыт: установщик ждёт'
Copy-Item "$env:SystemRoot\System32\PING.EXE" "$env:TEMP\WINWORD.EXE"
$w = Start-Process "$env:TEMP\WINWORD.EXE" '-n 12 127.0.0.1' -PassThru -WindowStyle Hidden
$pull = Start-Job { Start-Sleep 5; Remove-Item $args[0] } -ArgumentList $cmd
$o = Run $cmd; $o
Check 'флешку вынули во время ожидания' (-not (Test-Path $cmd) -and $code -eq 0 -and $o -match 'Открываю Word' -and $o -notmatch 'cannot be found')
Check 'просит закрыть Word' ($o -match 'закройте Word')
Check 'дождался закрытия' ($w.HasExited)
Run $off | Out-Null

'5. Нет интернета'
$broken = "$env:TEMP\broken.cmd"
$utf = New-Object Text.UTF8Encoding $false
[IO.File]::WriteAllText($broken, $text.Replace("SITE=$site", 'SITE=https://127.0.0.1:9'), $utf)
$o = Run $broken; $o
Check 'всё равно установлено' ($code -eq 0 -and (Value) -and (Same "$dir\manifest.xml"))
Check 'сказано про интернет' ($o -match 'Интернета сейчас нет')
Run $off | Out-Null

'6. Файл скопирован не до конца'
[IO.File]::WriteAllText($broken, $text.Substring(0, $text.IndexOf('<?xml')), $utf)
$o = Run $broken; $o
Check 'написано НЕ УСТАНОВЛЕНО, код 1' ($code -eq 1 -and $o -match 'НЕ УСТАНОВЛЕНО')
Check 'записи нет' (-not (Value))

if ($bad) { "Не прошло: $bad"; exit 1 }
'Всё прошло'
exit 0
