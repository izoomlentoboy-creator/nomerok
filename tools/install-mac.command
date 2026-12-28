#!/bin/bash
# Установка «Номерка» для Word на Mac: кладёт шаблон в папку автозагрузки Word.
# Запускать можно сколько угодно раз.
HERE="$(cd "$(dirname "$0")" && pwd)"
SRC="$HERE/Nomerok.dotm"
OFFICE="$HOME/Library/Group Containers/UBF8T346G9.Office"
DIR="$OFFICE/User Content.localized/Startup.localized/Word"

finish() { # окно остаётся открытым, пока итог не прочитали
  echo
  if [ -t 0 ]; then read -r -p "Нажмите Enter, чтобы закончить. "; fi
  exit "$1"
}

echo
if [ ! -f "$SRC" ]; then
  echo "НЕ УСТАНОВЛЕНО: рядом нет файла Nomerok.dotm. Распакуйте архив целиком."
  finish 1
fi
if [ ! -d "$OFFICE" ]; then
  echo "НЕ УСТАНОВЛЕНО: не нашёлся Word. Установите его, один раз откройте и повторите."
  finish 1
fi
if pgrep -xq "Microsoft Word"; then
  echo "Сохраните документы и закройте Word (Cmd+Q). Установка продолжится сама."
  while pgrep -xq "Microsoft Word"; do sleep 1; done
fi

mkdir -p "$DIR" 2>/dev/null
if ! cp "$SRC" "$DIR/Nomerok.dotm" 2>/dev/null; then
  # macOS может не пустить Терминал в папку Word, но Finder туда пускает
  READY="$(mktemp -d)/Номерок"
  mkdir -p "$READY"
  cp "$SRC" "$READY/Nomerok.dotm"
  ln -s "$DIR" "$READY/Автозагрузка Word"
  echo "Открылось окно. Перетащите в нём файл «Nomerok» на папку «Автозагрузка Word»."
  echo "Если Mac спросит, нажмите «Заменить»."
  open "$READY"
  T=0
  while [ -f "$READY/Nomerok.dotm" ]; do
    sleep 1; T=$((T + 1))
    if [ "$T" -ge "${NOMEROK_WAIT:-900}" ]; then echo; echo "НЕ УСТАНОВЛЕНО: файл не перенесли. Запустите установку ещё раз."; finish 1; fi
  done
fi

echo
echo "УСТАНОВЛЕНО. Откройте Word: кнопки «Номерка» – на вкладке «Главная», справа."
finish 0
