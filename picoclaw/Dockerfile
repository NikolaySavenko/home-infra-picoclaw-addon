ARG BUILD_FROM
FROM ${BUILD_FROM}

ARG PICOCLAW_VERSION=0.3.1

RUN apk add --no-cache ca-certificates tzdata curl tar \
    && curl -fsSL "https://github.com/sipeed/picoclaw/releases/download/v${PICOCLAW_VERSION}/picoclaw_Linux_arm64.tar.gz" \
       | tar -xz -C /usr/local/bin picoclaw \
    && chmod +x /usr/local/bin/picoclaw

# Calendar tools (calendar_mcp.py). lxml and cryptography come from Alpine: they are compiled
# packages, everything else exchangelib needs is pure Python from PyPI.
ARG EXCHANGELIB_VERSION=5.6.1
RUN apk add --no-cache python3 py3-pip py3-lxml py3-cryptography \
    && pip install --no-cache-dir --break-system-packages "exchangelib==${EXCHANGELIB_VERSION}" \
    && python3 -c "import exchangelib"
COPY calendar_mcp.py /opt/calendar/calendar_mcp.py

ENV PICOCLAW_HOME=/homeassistant/picoclaw \
    TZ=Europe/Moscow

COPY run.sh /run.sh
RUN chmod +x /run.sh

CMD ["/run.sh"]
