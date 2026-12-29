FROM python:3.12-slim

ENV PYTHONDONTWRITEBYTECODE=1 \
    PYTHONUNBUFFERED=1 \
    QILVESTOIR_HOST=0.0.0.0 \
    QILVESTOIR_NO_BROWSER=1 \
    QILVESTOIR_KEEP_ALIVE=1 \
    TMPDIR=/data/tmp

# libgl1/libglib2.0-0: opencv behind rapidocr-onnxruntime; libgomp1: onnxruntime;
# fonts-dejavu-core/extra: reportlab/pdf2docx text output, including italics.
# fonts-wqy-zenhei: Chinese, Japanese and Korean text.
# libreoffice-*: PowerPoint, old Office and OpenDocument files.
# fonts-liberation: same letter widths as Arial, Times New Roman and Courier New.
RUN apt-get update \
 && apt-get install -y --no-install-recommends \
      libgl1 libglib2.0-0 libgomp1 fonts-dejavu-core fonts-dejavu-extra fonts-wqy-zenhei \
      libreoffice-writer libreoffice-calc libreoffice-impress fonts-liberation \
 && rm -rf /var/lib/apt/lists/*

WORKDIR /app
COPY requirements.txt requirements-optional.txt ./
RUN pip install --no-cache-dir -r requirements.txt \
 && pip install --no-cache-dir -r requirements-optional.txt

COPY pdf_converter_app.py ./

RUN useradd --system --uid 10001 --home-dir /app qilvestoir \
 && mkdir -p /data/tmp \
 && chown -R qilvestoir /data /app
USER qilvestoir

VOLUME ["/data"]
EXPOSE 8765

HEALTHCHECK --interval=30s --timeout=5s --start-period=30s --retries=3 \
  CMD python -c "import urllib.request;urllib.request.urlopen('http://127.0.0.1:8765/',timeout=3)"

CMD ["python", "pdf_converter_app.py"]
