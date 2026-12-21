#!/data/data/com.termux/files/usr/bin/bash
cd "$(dirname "$0")" || exit 1
if ! command -v python3 >/dev/null 2>&1; then
  echo 'В Termux сначала установите Python: pkg install python'
  exit 1
fi
if [ ! -f server.py ] || [ ! -f web/index.html ] || [ ! -f web/app.js ] || [ ! -f web/app.css ]; then
  echo 'Распакуйте архив целиком. Рядом с этим файлом должны быть server.py и папка web.'
  exit 1
fi
# Reuse an existing database started in this folder by 0.1. Otherwise use Android's private files.
db="$HOME/.eska-novaya/eska-new.sqlite"
if [ -f new-data/eska-new.sqlite ]; then db="new-data/eska-new.sqlite"; fi
echo 'Откройте http://127.0.0.1:8790/ в браузере и не останавливайте Termux.'
exec python3 server.py --no-browser --db "$db" "$@"
