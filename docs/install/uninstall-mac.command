#!/bin/bash
# Удаление «Номерка» из Word на Mac. Документы не затрагиваются.
FILE="$HOME/Library/Containers/com.microsoft.Word/Data/Documents/wef/nomerok.xml"
if [ ! -e "$FILE" ]; then
  echo "«Номерок» не установлен."
elif rm "$FILE"; then
  echo "«Номерок» удалён. Перезапустите Word."
else
  echo "macOS не дала удалить файл: $FILE"
  exit 1
fi
