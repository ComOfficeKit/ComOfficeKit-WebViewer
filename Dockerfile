# The viewer service in a Linux container. scripts/build-image.sh builds it from a release of the ComOffice .NET
# package, both ways:
#
#   scripts/build-image.sh 1.19.1           comofficekit-viewer:1.19.1 and comofficekit-viewer:1.19.1-cjk
#   docker run --rm -p 8080:8080 -e COMOFFICEKIT_LICENSE_KEY comofficekit-viewer:1.19.1
#
# By hand: publish the service for linux-x64 into publish/, beside this file, then build. The publish puts the engine,
# the two fonts the package carries, the component and the pages beside the program.
#
#   dotnet publish server -c Release -r linux-x64 --self-contained false -o publish
#   docker build --platform linux/amd64 -t comofficekit-viewer .
#   docker build --platform linux/amd64 --build-arg FONTS=cjk -t comofficekit-viewer:cjk .
#
# Then open http://localhost:8080/. Settings go in as environment variables: -e AllowedOrigins=https://app.example.com,
# -e Workers=4; the README lists them.
#
# Microsoft's .NET 8 runtime image for web services is Debian 12, and listens on port 8080; the engine needs the
# distribution's libxml2 besides.
FROM mcr.microsoft.com/dotnet/aspnet:8.0

# Fonts. With none, the image has only the two fonts the package carries: Carlito, with Calibri's widths, and Caladea,
# with Cambria's; Chinese, Japanese and Korean text then has nothing to be drawn in. FONTS=cjk adds Noto Sans CJK and
# Noto Serif CJK (SIL Open Font Licence), which draw it. Liberation's fonts have the widths of Arial, Times New Roman
# and Courier New: add fonts-liberation2 to the list for them, and your own fonts as the README says.
ARG FONTS=
ARG VERSION=
RUN case "$FONTS" in "" | cjk) ;; *) echo "FONTS is cjk, or nothing" >&2; exit 1 ;; esac \
 && apt-get update \
 && apt-get install -y --no-install-recommends libxml2 $([ "$FONTS" = cjk ] && echo fonts-noto-cjk) \
 && rm -rf /var/lib/apt/lists/*

LABEL org.opencontainers.image.title="ComOffice viewer service" \
      org.opencontainers.image.description="Word, Excel and PowerPoint documents as page images, text and PDF, for <comofficekit-viewer>" \
      org.opencontainers.image.version="$VERSION"

WORKDIR /app
COPY publish/ .
# Not as root: the user Microsoft's image makes for applications. Documents are kept in /tmp unless WorkingDirectory
# says otherwise.
USER $APP_UID
EXPOSE 8080
# Healthy once a worker has the licence active and can take documents (/readyz). The runtime has no curl: the service
# asks itself.
HEALTHCHECK --interval=30s --timeout=10s --start-period=30s --retries=3 \
  CMD ["/app/comofficekit-viewer-service", "--health-check"]
ENTRYPOINT ["/app/comofficekit-viewer-service"]
