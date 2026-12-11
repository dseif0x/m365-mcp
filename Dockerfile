FROM python:3.11-slim AS build
WORKDIR /app
COPY requirements.txt .
RUN pip install --no-cache-dir --prefix=/install -r requirements.txt

FROM python:3.11-slim
# Run as a non-root user. /data holds the token cache (a writable volume).
RUN useradd -u 10001 -r -s /usr/sbin/nologin app \
 && mkdir -p /data && chown 10001 /data
COPY --from=build /install /usr/local
COPY m365_mcp /app/m365_mcp
WORKDIR /app
USER 10001
ENV HOST=0.0.0.0 PORT=8080 PYTHONUNBUFFERED=1 M365_TOKEN_CACHE=/data/token_cache.json
EXPOSE 8080
ENTRYPOINT ["python", "-m", "m365_mcp"]
CMD ["serve"]
