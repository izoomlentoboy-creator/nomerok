#!/bin/bash
# Удаление «Номерка» из Word на Mac. Документы не меняются.
DIR="$HOME/Library/Group Containers/UBF8T346G9.Office/User Content.localized/Startup.localized/Word"
if [ ! -e "$DIR/Nomerok.dotm" ]; then
  echo "«Номерок» не установлен."
elif rm "$DIR/Nomerok.dotm" 2>/dev/null; then
  echo "«Номерок» удалён. Перезапустите Word."
else
  echo "Удалите файл Nomerok.dotm в открывшейся папке и перезапустите Word."
  open "$DIR"
fi
