FROM python:3.12-slim

ENV DEBIAN_FRONTEND=noninteractive
ENV PYTHONDONTWRITEBYTECODE=1
ENV PYTHONUNBUFFERED=1

RUN apt-get update && apt-get install -y --no-install-recommends \
    bash \
    ca-certificates \
    curl \
    git \
    jq \
    libreoffice-calc \
    nodejs \
    npm \
    procps \
    && apt-get clean \
    && rm -rf /var/lib/apt/lists/*

RUN pip install --no-cache-dir \
    numpy==2.2.4 \
    openpyxl==3.1.5 \
    pandas==2.2.3 \
    pypdf==5.4.0 \
    scipy==1.15.2 \
    xlsxwriter==3.2.2

RUN npm install -g @anthropic-ai/claude-code@2.1.332 && npm cache clean --force

WORKDIR /workspace
COPY data/ /workspace/data/
