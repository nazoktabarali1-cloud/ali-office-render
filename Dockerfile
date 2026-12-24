FROM gotenberg/gotenberg:9-libreoffice

USER root
RUN apt-get update && apt-get install -y --no-install-recommends \
    fonts-vazirmatn \
    fonts-noto-core \
    fonts-dejavu \
    && fc-cache -fv \
    && rm -rf /var/lib/apt/lists/*
USER gotenberg

EXPOSE 3000
