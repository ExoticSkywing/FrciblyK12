#!/bin/bash
set -e

# 启动虚拟显示
export DISPLAY=${DISPLAY:-:99}
DISPLAY_NUM=${DISPLAY#:}

# 容器重启后 /tmp 里的 X lock/socket 可能残留，导致 Xvfb 启动失败。
rm -f "/tmp/.X${DISPLAY_NUM}-lock" "/tmp/.X11-unix/X${DISPLAY_NUM}"

Xvfb "$DISPLAY" -screen 0 1280x800x24 -nolisten tcp &
XVFB_PID=$!

# 等待 Xvfb 就绪；如果启动失败，直接退出让容器重启，而不是留下不可用的 DISPLAY。
for _ in $(seq 1 50); do
    if [ -S "/tmp/.X11-unix/X${DISPLAY_NUM}" ]; then
        break
    fi
    if ! kill -0 "$XVFB_PID" 2>/dev/null; then
        echo "Xvfb failed to start on DISPLAY=$DISPLAY" >&2
        exit 1
    fi
    sleep 0.1
done

if [ ! -S "/tmp/.X11-unix/X${DISPLAY_NUM}" ]; then
    echo "Xvfb did not become ready on DISPLAY=$DISPLAY" >&2
    exit 1
fi

# 启动 x11vnc（无密码，仅本地 VNC）
if [ -n "$VNC_PASSWORD" ]; then
    x11vnc -storepasswd "$VNC_PASSWORD" /tmp/vncpass >/dev/null
    x11vnc -display "$DISPLAY" -rfbauth /tmp/vncpass -forever -shared &
else
    x11vnc -display "$DISPLAY" -nopw -forever -shared &
fi

# 启动 noVNC（端口 6080 -> VNC 5900）
websockify --web=/usr/share/novnc 6080 localhost:5900 &

# 启动 FastAPI 后端
exec uvicorn main:app --host 0.0.0.0 --port 8000
