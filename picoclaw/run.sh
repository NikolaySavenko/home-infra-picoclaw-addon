#!/bin/sh
set -e

export PICOCLAW_HOME="${PICOCLAW_HOME:-/homeassistant/picoclaw}"
mkdir -p "${PICOCLAW_HOME}"

if [ ! -f "${PICOCLAW_HOME}/config.json" ]; then
    echo "PicoClaw config not found: ${PICOCLAW_HOME}/config.json"
    echo "Create it in /config/picoclaw/config.json (add-on sees it at ${PICOCLAW_HOME}/config.json) and restart the add-on."
    sleep 30
    exit 1
fi

exec /usr/local/bin/picoclaw gateway
