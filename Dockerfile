FROM debian:bookworm-slim
RUN apt-get update && DEBIAN_FRONTEND=noninteractive apt-get install -y --no-install-recommends \
    libreoffice-draw-nogui libreoffice-writer-nogui fonts-dejavu fonts-liberation fonts-crosextra-carlito fonts-crosextra-caladea \
    python3 python3-pip python3-pil python3-lxml && \
    pip3 install --break-system-packages python-docx==1.1.2 && rm -rf /var/lib/apt/lists/*
# LibreOffice writes a profile on first run; keep it inside the container.
ENV HOME=/tmp/home XDG_CONFIG_HOME=/tmp/home/.config XDG_DATA_HOME=/tmp/home/.local/share
COPY fonts-subst.conf /etc/fonts/conf.d/99-pub-subst.conf
COPY odg2docx.py convert.sh /usr/local/bin/
RUN chmod +x /usr/local/bin/convert.sh /usr/local/bin/odg2docx.py
WORKDIR /work
ENTRYPOINT ["convert.sh"]
