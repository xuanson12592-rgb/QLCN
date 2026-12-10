#!/bin/bash
# Giu tunnel cong khai -> sync_server (127.0.0.1:8765) luon song.
# Tunnel SSH pinggy (free, het han ~60 phut) — vong lap tu tao lai va ghi
# URL moi len tab Config!A1 tren Google Sheet de trang web tu tim thay.
# Chay nen qua cron @reboot.

BASE="/home/sonx1/QLCN/QLCN"
LOG="$BASE/tunnel_keep.log"
PY="/home/sonx1/venv/bin/python"
PROXY="proxy.hcm.fpt.vn:80"

cd "$BASE" || exit 1

while true; do
    ssh -T \
        -o StrictHostKeyChecking=no \
        -o UserKnownHostsFile=/dev/null \
        -o ServerAliveInterval=20 \
        -o ServerAliveCountMax=3 \
        -o ExitOnForwardFailure=yes \
        -o ConnectTimeout=25 \
        -o ProxyCommand="nc -X connect -x $PROXY %h %p" \
        -p 443 -R0:localhost:8765 a.pinggy.io </dev/null 2>&1 \
    | while IFS= read -r line; do
        echo "$(date '+%F %T') $line" >> "$LOG"
        url=$(echo "$line" | grep -oE "https://[a-zA-Z0-9-]+\.(free\.pinggy\.net|run\.pinggy-free\.link|[a-z0-9-]+\.pinggy\.link)" | head -1)
        if [ -n "$url" ]; then
            "$PY" "$BASE/set_tunnel_url.py" "$url" >> "$LOG" 2>&1
        fi
    done
    echo "$(date '+%F %T') tunnel mat - tao lai sau 10s" >> "$LOG"
    sleep 10
done
