ARG BUILD_FROM
FROM ${BUILD_FROM}

ARG PICOCLAW_VERSION=0.3.1

RUN apk add --no-cache ca-certificates tzdata curl tar \
    && curl -fsSL "https://github.com/sipeed/picoclaw/releases/download/v${PICOCLAW_VERSION}/picoclaw_Linux_arm64.tar.gz" \
       | tar -xz -C /usr/local/bin picoclaw \
    && chmod +x /usr/local/bin/picoclaw

ENV PICOCLAW_HOME=/homeassistant/picoclaw \
    TZ=Europe/Moscow

COPY run.sh /run.sh
RUN chmod +x /run.sh

CMD ["/run.sh"]
