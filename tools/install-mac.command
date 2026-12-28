#!/bin/bash
# Установка «Номерка» для Word на Mac: кладёт один файл в папку надстроек Word.
# Запускать можно сколько угодно раз.
DIR="$HOME/Library/Containers/com.microsoft.Word/Data/Documents/wef"
FILE="$DIR/nomerok.xml"

finish() { # окно остаётся открытым, пока итог не прочитали
  echo
  if [ -t 0 ]; then read -r -p "Нажмите Enter, чтобы закончить. "; fi
  exit "$1"
}

echo
echo "Устанавливаю «Номерок» для Word."
echo "Если macOS спросит разрешение на доступ к данным других приложений, нажмите «Разрешить»."
echo

if [ ! -d "$HOME/Library/Containers/com.microsoft.Word" ]; then
  echo "НЕ УСТАНОВЛЕНО: на этом компьютере не нашёлся Word."
  echo "Установите его, один раз запустите и повторите."
  finish 1
fi

mkdir -p "$DIR" 2>/dev/null
cat > "$FILE" 2>/dev/null <<'XML'
{{MANIFEST}}
XML

if grep -q "{{ID}}" "$FILE" 2>/dev/null; then
  echo "УСТАНОВЛЕНО."
  echo
  if pgrep -xq "Microsoft Word"; then
    echo "Осталось перезапустить Word: сохраните документы, нажмите в Word Cmd+Q и откройте его снова."
    echo "Пока Word не перезапущен, «Номерка» в нём не будет."
    echo
  fi
  echo "Потом в Word: «Главная», «Надстройки», «Номерок»."
  finish 0
fi

echo "НЕ УСТАНОВЛЕНО: macOS не разрешила записать файл в папку Word."
echo "Запустите установку ещё раз и нажмите «Разрешить»."
echo "Если вопрос не появляется: «Системные настройки», «Конфиденциальность и безопасность»,"
echo "«Файлы и папки», «Терминал», включите доступ к данным других приложений."
finish 1
