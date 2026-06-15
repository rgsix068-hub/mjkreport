# ============================================================
# Dockerfile — Daily Report Generator (Streamlit + Liberation Fonts)
# Deploy target: Railway.app
# ============================================================

FROM python:3.11-slim-bookworm

# ── System dependencies ─────────────────────────────────────
# TANPA --no-install-recommends untuk libreoffice-writer agar semua
# runtime dependency terinstall (libGL, libICE, libSM, dll)
RUN apt-get update \
    && apt-get install -y \
        fonts-liberation2 \
        fontconfig \
        libreoffice-writer \
        xvfb \
    && apt-get clean \
    && rm -rf /var/lib/apt/lists/* \
    && fc-cache -f -v

# ── Working directory ───────────────────────────────────────
WORKDIR /app

# LibreOffice membutuhkan HOME writable untuk config directory
ENV HOME=/app

# ── Python dependencies ─────────────────────────────────────
COPY requirements.txt .
RUN pip install --no-cache-dir -r requirements.txt

# ── Application code ────────────────────────────────────────
COPY app.py .
COPY template.docx .
COPY template.pdf .

# ── Expose port ─────────────────────────────────────────────
EXPOSE 8080

# ── Run Streamlit ───────────────────────────────────────────
ENV STREAMLIT_SERVER_HEADLESS=true
ENV STREAMLIT_BROWSER_GATHER_USAGE_STATS=false

ENTRYPOINT ["sh", "-c", "streamlit run app.py --server.port=${PORT:-8080} --server.address=0.0.0.0"]
