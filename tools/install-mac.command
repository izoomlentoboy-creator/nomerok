#!/bin/bash
# Установка «Номерка» для Word на Mac: кладёт один файл в папку надстроек Word.
DIR="$HOME/Library/Containers/com.microsoft.Word/Data/Documents/wef"
echo
echo "Устанавливаю «Номерок» для Word."
echo "Если macOS спросит разрешение на доступ к данным других приложений, нажмите «Разрешить»."
echo

if [ ! -d "$HOME/Library/Containers/com.microsoft.Word" ]; then
  echo "Не нашёл Word. Установите его, один раз запустите и повторите установку."
  exit 1
fi

if mkdir -p "$DIR" 2>/dev/null && cat > "$DIR/nomerok.xml" 2>/dev/null <<'XML'
{{MANIFEST}}
XML
then
  echo "Готово."
  if pgrep -xq "Microsoft Word"; then
    echo "Word сейчас открыт: сохраните документы, закройте его полностью (Cmd+Q) и запустите снова."
  fi
  echo "В Word откройте «Главная», затем «Надстройки» и выберите «Номерок»."
else
  echo "macOS не дала записать файл в папку Word."
  echo "Откройте «Системные настройки», «Конфиденциальность и безопасность», «Файлы и папки»,"
  echo "разрешите Терминалу доступ к данным других приложений и повторите установку."
  exit 1
fi
echo
