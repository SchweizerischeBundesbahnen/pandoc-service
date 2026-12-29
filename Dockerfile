# Copy uv from official image (version matches weasyprint-service)
FROM ghcr.io/astral-sh/uv:0.14.0@sha256:63f073253f2826c7776cfd6072c08003422c4ada0ed87c7edc734ad2358f2c7f AS uv-source
FROM ghcr.io/intechcore/container-healthcheck:0.1.6@sha256:102b99c45ae846f37aa11f1926c8c2c8591345c214558c82c1c4322dd27ff8f3 AS healthcheck

# ---------------------------------------------------------------- fonts stage
# The fonts of the Debian image and the fontconfig rules which choose among them, so the documents come out as
# they did on Debian. UBI has no Carlito, Liberation, Noto CJK or emoji fonts. The fontconfig package of UBI requires
# default-fonts-core-sans, whose Noto Sans would take sans-serif from DejaVu Sans: the rules reject the fonts
# of that package, which stay installed so that no file of an rpm package changes.
FROM debian:trixie-slim@sha256:faa19aad47c2bab02ff384beff2e98af8a452d6a089015a639b502e123d48979 AS fonts
# hadolint ignore=DL3008
RUN apt-get update && \
    apt-get --yes --no-install-recommends install \
    fontconfig \
    fonts-crosextra-carlito \
    fonts-dejavu \
    fonts-liberation \
    fonts-noto-cjk \
    fonts-noto-cjk-extra \
    fonts-noto-color-emoji

# The packages which own a file under the font directories, their copyright files, a dpkg database of these
# packages alone for the SBOM, and the active fontconfig rules, with fonts.conf including them by an absolute
# path for FONTCONFIG_FILE.
SHELL ["/bin/bash", "-o", "pipefail", "-c"]
RUN dpkg-query --search '/etc/fonts/*' '/usr/share/fonts/*' '/usr/share/fontconfig/*' | cut -d: -f1 | tr ',' '\n' | \
        tr -d ' ' | sort -u > /font-packages && \
    test -s /font-packages && \
    mkdir -p /licenses /sbom-root/etc /sbom-root/var/lib/dpkg && \
    cp /etc/os-release /sbom-root/etc/os-release && \
    xargs dpkg-query --status < /font-packages > /sbom-root/var/lib/dpkg/status && \
    while read -r package; do \
        mkdir -p "/licenses/${package}" "/sbom-root/usr/share/doc/${package}" && \
        cp "/usr/share/doc/${package}/copyright" "/licenses/${package}/" && \
        cp "/usr/share/doc/${package}/copyright" "/sbom-root/usr/share/doc/${package}/" || exit 1; \
    done < /font-packages && \
    mkdir -p /fontconfig/conf.d && \
    cp --dereference /etc/fonts/conf.d/*.conf /fontconfig/conf.d/ && \
    printf '%s\n' '<?xml version="1.0"?>' '<!DOCTYPE fontconfig SYSTEM "urn:fontconfig:fonts.dtd">' '<fontconfig>' \
        '  <selectfont><rejectfont>' \
        '    <glob>/usr/share/fonts/google-noto-vf/*</glob>' '    <glob>/usr/share/fonts/redhat-vf/*</glob>' \
        '  </rejectfont></selectfont>' '</fontconfig>' > /fontconfig/conf.d/01-reject-ubi-fonts.conf && \
    sed 's#<include ignore_missing="yes">conf.d</include>#<include ignore_missing="yes">/opt/pandoc/fontconfig/conf.d</include>#' \
        /etc/fonts/fonts.conf > /fontconfig/fonts.conf && \
    grep -q '/opt/pandoc/fontconfig/conf.d' /fontconfig/fonts.conf

# A CycloneDX SBOM of the font packages with Debian purls and licenses: the rpm database of the image does not know them
FROM anchore/syft:v1.58.0@sha256:1be4f32a53fdf0e20751603b88a26853044648089a017cc5cad7f5778a9fda03 AS sbom
ENV SYFT_FILE_METADATA_SELECTION=none
COPY --from=fonts /sbom-root /fonts-sbom-root
RUN ["/syft", "scan", "dir:/fonts-sbom-root", "--select-catalogers", "dpkg", "--source-name", "debian-fonts", "-o", "cyclonedx-json=/tmp/debian-fonts.cdx.json"]

# --------------------------------------------------------------- pandoc stage
# The binaries of pandoc and tectonic, and the cache of tectonic. Both binaries are static.
FROM registry.access.redhat.com/ubi10/ubi:10.3-1797916092@sha256:ed981255cbea5a1bab30f599846805f28e16c15eb56a8c3d780978cf2fa0c552 AS pandoc
ARG PANDOC_VERSION=3.15
ARG TECTONIC_VERSION=0.16.9
ARG TARGETARCH

# Install pandoc (downloaded binary) and the upstream pagebreak Lua filter
RUN curl -fsSL "https://github.com/jgm/pandoc/releases/download/${PANDOC_VERSION}/pandoc-${PANDOC_VERSION}-linux-${TARGETARCH}.tar.gz" -o /tmp/pandoc.tar.gz && \
    tar -xzf /tmp/pandoc.tar.gz -C /tmp && \
    mv "/tmp/pandoc-${PANDOC_VERSION}/bin/pandoc" /usr/local/bin/ && \
    mkdir -p /usr/local/share/pandoc/filters/common/ && \
    curl -fsSL https://raw.githubusercontent.com/pandoc/lua-filters/master/pagebreak/pagebreak.lua -o /usr/local/share/pandoc/filters/common/pagebreak.lua && \
    rm -rf /tmp/pandoc*

# Install tectonic (downloaded static binary) for the PDF/LaTeX target.
# Installed at /usr/bin/tectonic to match the path the health check probes.
# The musl static build is fetched directly (instead of the drop-sh installer)
# because upstream ships only an aarch64-unknown-linux-musl build for arm64 —
# there is no aarch64-unknown-linux-gnu asset, so the glibc auto-detecting
# installer 404s on arm64. The musl binary is fully static and runs on any Linux.
RUN case "${TARGETARCH}" in \
        amd64) TECTONIC_ARCH=x86_64 ;; \
        arm64) TECTONIC_ARCH=aarch64 ;; \
        *) echo "Unsupported architecture: ${TARGETARCH}" >&2; exit 1 ;; \
    esac && \
    curl --proto '=https' --tlsv1.2 -fsSL \
        "https://github.com/tectonic-typesetting/tectonic/releases/download/tectonic%40${TECTONIC_VERSION}/tectonic-${TECTONIC_VERSION}-${TECTONIC_ARCH}-unknown-linux-musl.tar.gz" \
        -o /tmp/tectonic.tar.gz && \
    tar -xzf /tmp/tectonic.tar.gz -C /usr/bin tectonic && \
    rm -f /tmp/tectonic.tar.gz

# Warm the tectonic bundle into the image. Tectonic fetches the TeX support files it needs on its first
# run and caches them, some 45 MB. Without this step that fetch happens on the first pdf conversion of a
# fresh container, which makes that conversion depend on the network and fail intermittently.
#
# TECTONIC_CACHE_DIR pins the cache to a fixed path. The default is under $HOME, so a container started
# with --user would look elsewhere and download the bundle again.
ENV TECTONIC_CACHE_DIR=/opt/tectonic-cache

# The warm-up document carries one instance of every construct the service converts, because tectonic
# fetches files on demand: pandoc's latex template requests graphicx, longtable, booktabs, array, ulem,
# fancyvrb, geometry and the math fonts only for the matching content, the docx filters add colortbl and
# soul through header-includes, and each heading size and each highlighting style needs its own font file.
#
# Each file is a separate request, and the bundle host answers 429 to a build machine that asks too
# fast. Tectonic gives up after three retries roughly half a second apart, which such a limit outlives,
# so the compile is repeated with a growing pause. Every attempt keeps what it already cached, which
# walks the cache to completion. A build that never gets there fails on the missing pdf, on purpose.
# The document is compiled in each size of the body LaTeX knows, which loads a file of its own.
COPY warmup/warmup.md warmup/warmup.png /tmp/warmup/
RUN for size in 10pt 11pt 12pt; do \
        rm -f /tmp/warmup.pdf; \
        for delay in 0 20 40 60 90 120; do \
            [ "${delay}" -eq 0 ] || { echo "warm-up failed, retrying in ${delay}s"; sleep "${delay}"; }; \
            pandoc /tmp/warmup/warmup.md -o /tmp/warmup.pdf --pdf-engine=tectonic --resource-path=/tmp/warmup -V "fontsize=${size}" && break; \
        done; \
        test -f /tmp/warmup.pdf || exit 1; \
    done && \
    chmod -R a+rX "${TECTONIC_CACHE_DIR}" && \
    rm -rf /tmp/warmup /tmp/warmup.pdf

# From here on tectonic reads only its cache: a conversion never waits for the bundle host, nor fails
# when it cannot be reached. A file the warm-up missed fails the conversions which need it, each time,
# and the check at the end of the build fails on it.
RUN mv /usr/bin/tectonic /usr/bin/tectonic-bundle && \
    printf '#!/bin/sh\nexec /usr/bin/tectonic-bundle --only-cached "$@"\n' > /usr/bin/tectonic && \
    chmod 755 /usr/bin/tectonic

# ---------------------------------------------------------------- rootfs stage
# The runtime is UBI micro: bash and coreutils, but no package manager. Its root filesystem is filled here with
# dnf --installroot from the full UBI image, so the rpm database of the runtime lists every package, and dnf,
# microdnf and rpm stay out of it. Pango for WeasyPrint, which draws the SVG of a document (weasysvg), with HarfBuzz,
# whose package carries libharfbuzz-subset to subset fonts fast, fontconfig for fc-list and fc-match, and poppler-utils
# for pdftocairo, which weasysvg-convert flattens SVG for Word with. ca-certificates is the trust store: UBI micro
# has none.
# The packages of UBI micro are upgraded first: the digest pins only the start, the fixes of the repository apply.
FROM registry.access.redhat.com/ubi10/ubi-micro:10.3-1797495513@sha256:1521ee33ad17174d49e378027232eaf0ca114288e4db3a1d9e6a1a73febfd805 AS micro
FROM registry.access.redhat.com/ubi10/ubi:10.3-1797916092@sha256:ed981255cbea5a1bab30f599846805f28e16c15eb56a8c3d780978cf2fa0c552 AS rootfs
COPY --from=micro / /rootfs
# hadolint ignore=DL3041
RUN dnf --assumeyes --installroot=/rootfs --releasever=10 --nodocs upgrade && \
    dnf --assumeyes --installroot=/rootfs --releasever=10 --setopt=install_weak_deps=0 --nodocs install \
        ca-certificates fontconfig harfbuzz pango poppler-utils && \
    dnf --installroot=/rootfs clean all && \
    rm -rf /rootfs/var/cache/dnf /rootfs/var/log/dnf* && \
    useradd --root /rootfs --uid 1000 --user-group --create-home --shell /bin/bash appuser

# ---------------------------------------------------------------- python stage
# Python, the venv and the fonts of Word are built where awk, sed and curl exist, at the paths the runtime uses.
FROM registry.access.redhat.com/ubi10/ubi:10.3-1797916092@sha256:ed981255cbea5a1bab30f599846805f28e16c15eb56a8c3d780978cf2fa0c552 AS python
COPY --from=uv-source /uv /usr/local/bin/uv
WORKDIR /opt/pandoc
COPY .tool-versions pyproject.toml uv.lock ./
# Install Python via uv to /opt/python (version from .tool-versions file).
# pip comes with it, and nothing in the image uses it: uv installs the packages.
# Removed here, so the scanners do not report the packages it vendors.
# Compiled to bytecode here: the user of the service cannot write __pycache__ and would compile at each start.
ENV UV_PYTHON_INSTALL_DIR=/opt/python
SHELL ["/bin/bash", "-o", "pipefail", "-c"]
RUN PYTHON_VERSION=$(awk '/^python / {print $2}' .tool-versions) && \
    uv python install --no-cache --compile-bytecode "${PYTHON_VERSION}" && \
    rm -rf /opt/python/*/lib/python3.*/site-packages/pip* /opt/python/*/lib/python3.*/ensurepip/_bundled /opt/python/*/bin/pip*
# The image has no compiler, so every package installs from a wheel: --no-build
# fails the build on a package without one for this Python. --no-cache keeps the
# downloads out of the image, the venv holds what runs.
RUN uv sync --frozen --no-dev --no-install-project --no-build --no-cache --compile-bytecode

# Open fonts as wide and as high as the fonts of Word they stand for, which app/docx_document_styles.py maps
# the fonts of Word to: fonts/metric_fonts.py makes them from the outlines of open fonts and the metrics of Word,
# Metric Math the font of equations from STIX Two Math and Cambria Math.
# The open fonts and their licenses come from fixed commits, checked against fonts/sources.sha256.
ARG GOOGLE_FONTS_COMMIT=86aced91de05cd4f96a06838124cca45be337b2b
ARG SELAWIK_COMMIT=89362e84731d1f5777fa078fd4d5ebbd339e4378
ARG SELAWIK_VERSION=1.01
COPY fonts/metric_fonts.py fonts/word_metrics.json fonts/sources.sha256 /tmp/fonts/
RUN google="https://raw.githubusercontent.com/google/fonts/${GOOGLE_FONTS_COMMIT}/ofl" && \
    sources=/tmp/fonts/sources && \
    mkdir -p "${sources}" && \
    curl -fsSL -o "${sources}/Archivo[wdth,wght].ttf" "${google}/archivo/Archivo%5Bwdth,wght%5D.ttf" && \
    curl -fsSL -o "${sources}/Archivo-Italic[wdth,wght].ttf" "${google}/archivo/Archivo-Italic%5Bwdth,wght%5D.ttf" && \
    curl -fsSL -o "${sources}/Archivo-OFL.txt" "${google}/archivo/OFL.txt" && \
    curl -fsSL -o "${sources}/Gelasio[wght].ttf" "${google}/gelasio/Gelasio%5Bwght%5D.ttf" && \
    curl -fsSL -o "${sources}/Gelasio-Italic[wght].ttf" "${google}/gelasio/Gelasio-Italic%5Bwght%5D.ttf" && \
    curl -fsSL -o "${sources}/Gelasio-OFL.txt" "${google}/gelasio/OFL.txt" && \
    curl -fsSL -o "${sources}/STIXTwoMath-Regular.ttf" "${google}/stixtwomath/STIXTwoMath-Regular.ttf" && \
    curl -fsSL -o "${sources}/STIXTwoMath-OFL.txt" "${google}/stixtwomath/OFL.txt" && \
    curl -fsSL -o "${sources}/Selawik_Release.zip" "https://github.com/microsoft/Selawik/releases/download/${SELAWIK_VERSION}/Selawik_Release.zip" && \
    curl -fsSL -o "${sources}/Selawik-LICENSE.txt" "https://raw.githubusercontent.com/microsoft/Selawik/${SELAWIK_COMMIT}/LICENSE.txt" && \
    sed "s|  |  ${sources}/|" /tmp/fonts/sources.sha256 > /tmp/fonts/sources.paths && \
    sha256sum -c /tmp/fonts/sources.paths && \
    .venv/bin/python /tmp/fonts/metric_fonts.py build "${sources}" /tmp/fonts/word_metrics.json /usr/local/share/fonts/metric && \
    cp "${sources}"/*.txt /usr/local/share/fonts/metric/ && \
    rm -rf /tmp/fonts

# rsvg-convert is weasysvg-convert, in a directory of its own, which pandoc gets first in PATH (app/svg_renderer.py)
RUN mkdir -p /opt/weasysvg/bin && \
    ln -s /opt/pandoc/.venv/bin/weasysvg-convert /opt/weasysvg/bin/rsvg-convert

# --------------------------------------------------------------- runtime stage
# Red Hat backports fixes into the releases of RHEL 10, where Debian keeps findings without a fix in the libraries the
# service loads. The runtime has no package manager.
FROM scratch
COPY --from=rootfs /rootfs /

# The fonts of the Debian image, their copyright files and their SBOM. No rpm package owns these paths.
# FONTCONFIG_FILE selects Debian's rules.
COPY --from=fonts /usr/share/fonts /usr/share/fonts
COPY --from=fonts /licenses /usr/share/doc
COPY --from=sbom /tmp/debian-fonts.cdx.json /usr/share/doc/
COPY --from=fonts /fontconfig /opt/pandoc/fontconfig
COPY --from=python /usr/local/share/fonts/metric /usr/local/share/fonts/metric

COPY --from=pandoc /usr/local/bin/pandoc /usr/local/bin/pandoc
COPY --from=pandoc /usr/local/share/pandoc /usr/local/share/pandoc
COPY --from=pandoc /usr/bin/tectonic /usr/bin/tectonic-bundle /usr/bin/
COPY --from=pandoc /opt/tectonic-cache /opt/tectonic-cache

ARG APP_IMAGE_VERSION=0.0.0
ENV WORKING_DIR="/opt/pandoc"
ENV PANDOC_SERVICE_VERSION="${APP_IMAGE_VERSION}" \
    FONTCONFIG_FILE="${WORKING_DIR}/fontconfig/fonts.conf" \
    TECTONIC_CACHE_DIR=/opt/tectonic-cache

WORKDIR "${WORKING_DIR}"

# Python and the venv the python stage built with uv. The runtime has no uv: the venv is first in PATH.
COPY --from=python /opt/python /opt/python
COPY --from=python /opt/pandoc/.venv /opt/pandoc/.venv
COPY --from=python /opt/weasysvg /opt/weasysvg

# Put the venv on PATH (so python/pandoc tooling resolves without activation) and
# set PYTHONPATH to the working dir.
ENV PATH="${WORKING_DIR}/.venv/bin:/usr/local/sbin:/usr/local/bin:/usr/sbin:/usr/bin:/sbin:/bin" \
    PYTHONPATH=${WORKING_DIR}

# Create and configure logging directory (owned by appuser), and the build timestamp
SHELL ["/bin/bash", "-o", "pipefail", "-c"]
RUN mkdir -p "${WORKING_DIR}/logs" && \
    chown 1000:1000 "${WORKING_DIR}/logs" && \
    chmod 777 "${WORKING_DIR}/logs" && \
    date -u +"%Y-%m-%dT%H:%M:%SZ" > "${WORKING_DIR}/.build_timestamp"

COPY ./app/*.py "${WORKING_DIR}/app/"
RUN python -m compileall -q "${WORKING_DIR}/app"

COPY entrypoint.sh "${WORKING_DIR}/entrypoint.sh"
COPY --from=healthcheck /container-healthcheck /usr/local/bin/container-healthcheck
RUN chmod +x "${WORKING_DIR}/entrypoint.sh" && \
    fc-cache -f

# The filters by the format they read, and those for any format
COPY filters/html/ "/usr/local/share/pandoc/filters/html/"
COPY filters/docx/ "/usr/local/share/pandoc/filters/docx/"
COPY filters/common/ "/usr/local/share/pandoc/filters/common/"

# The cache holds what a conversion of DOCX to PDF needs, in every size of the body: see warmup/warmup_docx.py
RUN --mount=type=bind,source=warmup,target=/tmp/warmup,rw \
    python /tmp/warmup/warmup_docx.py /tmp/warmup && \
    test -f /tmp/warmup/done

# Switch to non-root user (numeric uid:gid of appuser, resolvable by any host)
USER 1000:1000

# Asks /health, over HTTPS where TLS_CERT_FILE is set. The service always listens on 9082 and does not read PORT:
# HEALTHCHECK_PORT wins over PORT, so a PORT in the environment of the container does not mislead the check.
ENV HEALTHCHECK_PORT=9082
HEALTHCHECK --interval=30s --timeout=5s --start-period=10s --retries=3 \
  CMD ["container-healthcheck"]

ENTRYPOINT ["./entrypoint.sh"]

LABEL maintainer="SBB Polarion Team <polarion-opensource@sbb.ch>"
