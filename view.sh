#!/bin/bash
# Открыть таблицу в приложении Table: ./view.sh <файл.xlsx|.csv>   (без аргумента — последний файл)
set -e
cd "$(dirname "$0")"
if [ -n "$1" ]; then
  ABS="$(cd "$(dirname "$1")" && pwd)/$(basename "$1")"
  open -a "$(pwd)/Table.app" --args "$ABS"
else
  open -a "$(pwd)/Table.app"
fi
