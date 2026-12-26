#!/bin/sh
# Builds the viewer service's two Linux images from a release of the ComOffice .NET package, and pushes nothing:
#   comofficekit-viewer:<version>       the fonts the package carries
#   comofficekit-viewer:<version>-cjk   and Noto CJK, for Chinese, Japanese and Korean
#
#   scripts/build-image.sh              the package already in packages/
#   scripts/build-image.sh 1.19.1       that release, fetched into packages/ first (scripts/fetch-package.sh)
#
# IMAGE names the images (comofficekit-viewer by default): IMAGE=registry.example.com/viewer scripts/build-image.sh.
# It needs the .NET 8 SDK and Docker. The engine is linux-x64, so the images are linux/amd64 on any machine.
set -eu
cd "$(dirname "$0")/.."
[ -z "${1:-}" ] || scripts/fetch-package.sh "$1" > /dev/null
set -- packages/ComOfficeKit.*.nupkg
[ $# -eq 1 ] && [ -f "$1" ] || { echo "packages/ must hold one ComOfficeKit package: run scripts/fetch-package.sh" >&2; exit 1; }
version="$(basename "$1" .nupkg)"
version="${version#ComOfficeKit.}"
image="${IMAGE:-comofficekit-viewer}"

rm -rf publish
dotnet publish server -c Release -r linux-x64 --self-contained false -o publish "-p:ComOfficeKitVersion=$version" \
  --nologo -v quiet
docker build -q --platform linux/amd64 --build-arg "VERSION=$version" -t "$image:$version" . > /dev/null
docker build -q --platform linux/amd64 --build-arg "VERSION=$version" --build-arg FONTS=cjk -t "$image:$version-cjk" . > /dev/null
echo "$image:$version"
echo "$image:$version-cjk"
