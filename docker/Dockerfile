# syntax=docker/dockerfile:1

FROM mcr.microsoft.com/powershell:7.4-ubuntu-24.04

RUN apt-get update && apt-get install -y --no-install-recommends \
    libimage-exiftool-perl \
    ca-certificates \
    && rm -rf /var/lib/apt/lists/*

RUN groupadd --gid 10001 appuser && \
    useradd --uid 10001 --gid appuser --shell /bin/false --create-home appuser

WORKDIR /app
COPY --chown=appuser:appuser lib/ ./lib/
COPY --chown=appuser:appuser SmartMediaCommon.ps1 Start-SmartMediaUI.ps1 Tag-MediaPhotos.ps1 Tag-MediaPhotosBatch.ps1 Build-CentralTagsDictionary.ps1 Sync-MediaXmpSidecars.ps1 Set-MediaAuthor.ps1 SmartMediaSorter.ps1 Find-MediaDuplicates.ps1 Remove-DuplicateFolders.ps1 ./

USER appuser

HEALTHCHECK --interval=60s --timeout=5s --start-period=5s --retries=2 \
    CMD ["pwsh", "-NoProfile", "-Command", "if (-not (Get-Command exiftool -ErrorAction SilentlyContinue)) { exit 1 }"]

ENTRYPOINT ["pwsh", "-NoProfile", "-File", "/app/Tag-MediaPhotos.ps1"]
