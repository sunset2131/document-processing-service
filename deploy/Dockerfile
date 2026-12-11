FROM python:3.12-slim-bookworm

ARG LIBREOFFICE_VERSION=4:7.4.7-1+deb12u14
WORKDIR /app
RUN apt-get update \
    && apt-get install -y --no-install-recommends \
        fonts-noto-cjk fonts-wqy-zenhei libseccomp2 \
        "libreoffice-writer=${LIBREOFFICE_VERSION}" "libreoffice-calc=${LIBREOFFICE_VERSION}" \
    && rm -rf /var/lib/apt/lists/* \
    && groupadd --gid 10001 documents \
    && useradd --no-create-home --uid 10001 --gid documents documents \
    && install -d -m 0700 -o documents -g documents /work

COPY pyproject.toml ./
COPY src/ ./src/
RUN pip install --no-cache-dir --timeout 60 .

ENV DOCUMENT_WORK_ROOT=/work DOCUMENT_PORT=8000 PYTHONDONTWRITEBYTECODE=1
USER 10001:10001
EXPOSE 8000
CMD ["python", "-m", "document_service"]
