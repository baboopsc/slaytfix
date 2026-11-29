FROM python:3.12-slim

# LibreOffice + PowerPoint fontlariyla birebir ayni olculere sahip fontlar
# (Carlito = Calibri, Caladea = Cambria, Liberation = Arial/Times New Roman)
RUN apt-get update && apt-get install -y --no-install-recommends \
        libreoffice-impress \
        fonts-crosextra-carlito fonts-crosextra-caladea \
        fonts-liberation fonts-liberation2 fonts-dejavu fonts-noto-core \
    && rm -rf /var/lib/apt/lists/* \
    && fc-cache -f

WORKDIR /app
COPY requirements.txt .
RUN pip install --no-cache-dir -r requirements.txt
COPY . .

ENV PORT=10000
CMD gunicorn -w 1 --threads 4 -t 300 -b 0.0.0.0:$PORT app:app
