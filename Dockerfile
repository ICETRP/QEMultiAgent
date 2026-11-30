# Official Playwright image: Chromium + all its system libraries preinstalled.
# Keep the tag in sync with the playwright version pinned below.
FROM mcr.microsoft.com/playwright/python:v1.65.2-noble

ENV PYTHONUNBUFFERED=1 \
    PIP_NO_CACHE_DIR=1 \
    PLAYWRIGHT_BROWSERS_PATH=/ms-playwright \
    DATA_DIR=/var/data

WORKDIR /app
COPY requirements.txt .
RUN pip install --break-system-packages -r requirements.txt "playwright==1.65.2" \
    # bake the Copilot runtime into the image instead of downloading it on first request
    && python -m copilot download-runtime --in-process

COPY app ./app
COPY samples ./samples
# shipped in the "Download app (.zip)" package from the home page
COPY setup.bat run.bat OFFICE-SETUP.md README.md .env.example requirements.txt Dockerfile render.yaml .gitignore .gitattributes ./

EXPOSE 10000
# One worker: test runs are tracked in-process and SQLite lives on the attached disk.
CMD ["sh", "-c", "uvicorn app.main:app --host 0.0.0.0 --port ${PORT:-10000} --workers 1"]
