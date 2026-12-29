# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## Development Commands

### Testing
```bash
# Run all tests with coverage (requires >=90% coverage)
uv run tox

# Run Python tests only
uv run pytest -v

# Run specific test file
uv run pytest tests/test_docx_post_process.py -v

# Run linting and type checking
uv run tox -e lint
```

### Code Quality
```bash
# Run pre-commit hooks on all files
uv run pre-commit run --all

# Format code with ruff
uv run ruff format

# Check code with ruff
uv run ruff check

# Type check with ty
uv run ty check
```

### Docker Development
```bash
# Build Docker image
docker build --build-arg APP_IMAGE_VERSION=0.0.0 --file Dockerfile --tag pandoc-service:0.0.0 .

# Run development container
docker run --init --detach --publish 9082:9082 --name pandoc-service pandoc-service:0.0.0

# Run with docker-compose
docker-compose up -d

# Stop container
docker container stop pandoc-service
```

### Container Testing
```bash
# Structure test
container-structure-test test --image pandoc-service:local --config ./tests/container/container-structure-test.yaml

# Integration test script
bash tests/shell/test_pandoc_service.sh
```

## Fixing a conversion

Word is the reference of every conversion: of a DOCX to PDF, and of the DOCX of an HTML. A fix is done
when its result matches Word, the corpus did not get worse, and the PR shows both.

1. Make the smallest document which shows the problem. Export it to PDF with Word.
   - Word for Mac exports every DOCX of a folder into another folder. Both folders must exist.
   - Both must be under `~/Library/Containers/com.microsoft.Word/Data/`. Word saves nowhere else.

   ```bash
   word=~/Library/Containers/com.microsoft.Word/Data/fix
   mkdir -p "$word/docx" "$word/pdf" && cp case.docx "$word/docx/"
   tools/corpus/word-macos/export.sh "$word/docx" "$word/pdf"
   ```

2. Measure the problem in Word's PDF and in the service's PDF, for example the baselines with pypdfium2.
3. Write a test which fails before the fix. Its docstring names the value Word gives.
4. Fix it. Measure again against Word, not against what the fix intends.
5. Add a visual test for every change a reader can see (see `tests/visual.py`).
   - Make the reference with `UPDATE_VISUAL_REFERENCES=1`.
   - Look at every new or changed PNG before the commit.
6. For a change of the DOCX of an HTML, open the DOCX in Word and look at it.
   - The DOCX is what the user gets. The PDF of the service shows only what pandoc-service reads from it.
7. Run the corpus with the image of the branch, and compare it with `corpus/baseline.json`.
   - Run the three checks of CI (`.github/workflows/corpus.yml`): Word for Mac, its free fonts, and Word for Windows.

   ```bash
   docker build --tag pandoc-service:branch .
   corpus() { uv run --group test python -m tools.corpus.corpus "$@"; }
   corpus all --image pandoc-service:branch --out out/corpus/image --against
   corpus all --image pandoc-service:branch --docx corpus/docx-free --reference macos-free --out out/corpus/free --site macos-free --variant image --against
   corpus score --out out/corpus/windows --pdf out/corpus/image/pdf --reference windows --variant image --against
   ```

   - Every line `worse:` is a regression. Find its cause and fix it before the push.
   - The CI job `corpus` fails on a regression. Its log names the documents, its summary holds the scores.
   - Write a better score to the baseline only in a PR that says why it is better.
8. Show the change in the PR description: an image of before, after and Word, and why the result matches Word.

A review by a bot does not render the PDF. It is no evidence that the layout is right.

## Architecture Overview

### Core Components
- **app/pandoc_controller.py**: FastAPI application with REST endpoints and conversion logic
- **app/pandoc_service_application.py**: Application entry point with logging setup
- **app/docx_post_process.py**: DOCX-specific post-processing (tables, images)
- **app/docx_references_post_process.py**: DOCX table-of-contents and field update post-processing
- **app/pptx_post_process.py**: PPTX slide size post-processing
- **app/schema.py**: Pydantic models for API responses
- **app/svg_processor.py**: Finds SVGs in incoming HTML and rasterizes them to PNG (port of weasyprint-service's `SvgProcessor`)
- **app/svg_renderer.py**: weasysvg draws the SVG; no browser runs. pdf, latex, html and epub keep the SVG (pandoc finds `rsvg-convert`, a link to `weasysvg-convert`, in `/opt/weasysvg/bin`), other targets get a PNG drawn by weasysvg. `SVG_RENDERER` other than `weasysvg` is logged as no longer supported
- **app/docx_svg_layers.py**: Adds the flat SVG of each weasysvg PNG to its DOCX picture (`asvg:svgBlip`), after `docx_post_process`. pandoc makes no PNG fallback under `--sandbox`, so the service writes both. The query parameter `svg_in_docx=false` leaves the flat SVG out: the PNG alone
- **app/constants.py**: Small env-var helpers (`get_bool_env`)
- **app/prometheus_metrics.py**, **app/pandoc_metrics.py**, **app/metrics_server.py**: Prometheus metrics instrumentation (incl. SVG metrics)

### Security Model
- Pandoc runs with `--sandbox` by default (`PANDOC_SANDBOX`, see `is_sandbox_enabled`), so a document cannot make it read a network address or a container path. Lua filters, `--reference-doc`, tectonic and `data:` URI images are unaffected. tectonic runs outside that sandbox and reads what the TeX names, so on the pdf and latex targets `filters/common/strip_raw_tex.lua` drops the raw TeX of the document and the file-reading primitives inside math, and `filters/common/strip_document_images.lua` drops images whose address is neither a `data:` URI nor in pandoc's media bag, which covers every source format. Both run before the docx filters emit their own raw LaTeX.
- On html -> docx, `app/html_embedded_images.py` writes the `data:` images of `<img>` into a directory of the conversion, and `filters/html/html_embedded_images.lua` loads them into the media bag: a `data:` URI kept as a string through every filter took pandoc gigabytes (#271). The filter reads only the names the service gives an image, from the directory in `PANDOC_SERVICE_IMAGES_DIR`, an environment variable a document cannot set; the sandbox still blocks every path a document names. `{{IMG:...}}` placeholders of `filters/html/inline_styles.lua` get their `data:` URI back before the directory is removed. `finish_docx` also empties `descr` of the `pic:cNvPr` of each extracted image: pandoc writes the `src` there, a name with a random token (#289).
- Uses allowlisted pandoc options to prevent command injection
- Direct subprocess calls to pandoc binary (no shell=True)
- Input validation with 200MB request size limit
- Format validation for source/target combinations
- Optional TLS on both servers (`app/tls.py`): `TLS_CERT_FILE`, `TLS_KEY_FILE`, `TLS_KEY_PASSWORD`, `TLS_CLIENT_CA_FILE`, `TLS_CLIENT_AUTH` (none/optional/required) for the API, the same five with a `METRICS_TLS_` prefix for the metrics server, configured independently. Unset means plain HTTP (default); an incomplete configuration fails at startup rather than falling back, and the material is loaded before either server listens (`load_tls_options`), so a mismatched key or a wrong password also stops the start. The container healthcheck is the static binary of `intechcore/container-healthcheck`, which our services share. It follows the configured scheme and, over TLS, verifies the server like a client: it trusts `TLS_CERT_FILE` itself, checks the first name of its subjectAltName and connects to loopback.
- Optional API key on the conversion and template endpoints (`app/auth.py`): set `API_KEY` (comma-separated list allowed) and clients send `X-API-Key` or `Authorization: Bearer`. Unset means disabled, which is the default. `/health`, `/version`, `/static` and `/api/docs` stay open so the healthcheck keeps working. The key is checked twice: the `check_api_key` middleware rejects a protected path before `check_request_size` buffers the body, and the route dependency stays for the OpenAPI schema and for a route the middleware misses. `app/auth.py` holds the protected paths (`is_protected_path`), so the two cannot drift apart.

### Conversion Pipeline
1. Request validation (format, size, encoding)
2. For HTML sources: SVG drawn with weasysvg (`preprocess_html_svgs` → `SvgProcessor` → `WeasysvgRasterizer`), so SVGs render in targets with weak SVG support (e.g. Word). Best effort: if the drawing fails, the HTML passes through unchanged.
3. Pandoc subprocess execution with security constraints
4. Post-processing (especially for DOCX files)
5. Response formatting with appropriate MIME types

### Lua filters
The filters lie in a folder per format they read, as the image installs them under `/usr/local/share/pandoc/filters/`:
- `filters/html/`: HTML input.
- `filters/docx/`: DOCX input, to PDF and LaTeX.
- `filters/common/`: any input, such as the filters of the sandbox and the nested tables of LaTeX. `pagebreak.lua` comes from pandoc's lua-filters at build time.

A request may still name a filter by its path before the folders: `ALLOWED_PANDOC_OPTIONS` maps it to the new one.

`filters/html/inline_styles.lua` writes a styled table and a paragraph with an indent or an alignment as raw OOXML, where pandoc's writer sees no comment. The filter writes the markers of such a comment itself and names the comment to the writer in a paragraph at the end of the document, with the bookmark `pandoc_service_comments`; the writer makes the entry in `word/comments.xml`, and `app/docx_post_process.py` removes the paragraph.

### Fonts of Word
The image has open fonts in place of the fonts of Word, each as wide and as high: `SUBSTITUTES` in `app/docx_document_styles.py` maps the names.
- `fonts/metric_fonts.py build` makes the Metric families in the image build: open outlines with the advances and line metrics of `fonts/word_metrics.json`.
- Metric Math stands for Cambria Math: STIX Two Math fitted into the glyph heights, script forms, larger forms and MATH constants of Cambria Math. Each larger form of Cambria Math gets a glyph of its own, since TeX takes the first large enough.
- `fonts/metric_fonts.py extract` writes that file from the fonts of Word. Run it by hand only; never commit a font of Word.
- The Dockerfile downloads the open fonts from fixed commits and checks them against `fonts/sources.sha256`.

### SVG to PNG conversion
- Runs only for `source_format == "html"`, before pandoc.
- Density is a device scale factor: per-request `scale_factor` query param (overrides `DEVICE_SCALE_FACTOR` env, default 1.0). docx-exporter sends its "Image density" setting via this param.
- Size and density are separate. `SvgProcessor._drawn_size_px` reads the size the document states on the `<img>` style and brings it inside `max-width`/`max-height`; `_render_size_px` is that size for the rasterizer, capped; `_apply_img_dimensions` writes the drawn size back as a `width`/`height` **attribute**, which is what the writer of every target reads (`filters/html/inline_styles.lua` carries a style onto the attribute for docx alone, and `app/html_image_pre_process.py` skips an `<img>` that already carries one). Where the document states no size a length can be read from, the SVG's own size is the one drawn, as before; a percentage is left for the target to resolve.
- weasysvg patches WeasyPrint once, when the controller is imported (`configure_svg_renderer`). Tunable via `ENABLE_SVG_CONVERSION` and `DEVICE_SCALE_FACTOR` (see README). PDFium draws one PNG at a time (`_PDFIUM_LOCK`).

### Supported Formats
- **Source**: docx, epub, fb2, html, json, latex, markdown, rtf, textile
- **Target**: docx, epub, fb2, html, json, latex, markdown, odt, pdf, plain, pptx, rtf, textile

### Key Configuration
- **Python** required (see `.tool-versions` for exact version)
- **uv** for dependency management (`--frozen` flag used in CI)
- **Ruff** for linting (line length: 240, TCH rule enforces `if TYPE_CHECKING:` import guards)
- **ty** (Astral) for type checking; missing annotations are enforced by ruff `ANN` rules
- **Pytest** with >=90% coverage requirement; the SVG tests draw with a real weasysvg (`pytest-asyncio`), which needs Pango (`DYLD_LIBRARY_PATH` in `tox.ini` on macOS)
- **Base image**: Red Hat UBI 10 micro, as weasyprint-service has it. The `rootfs` stage fills it with `dnf --installroot` from the full UBI image: the runtime has no package manager, no uv and no curl, and no `grep`, `sed`, `awk`, `find` or `which`. A check in the structure test uses shell builtins or Python. On x86_64 it needs a CPU with x86-64-v3
- **Fonts from Debian**: the `fonts` stage installs the font packages, the runtime takes their files, copyright files and fontconfig rules (`/opt/pandoc/fontconfig`, selected by `FONTCONFIG_FILE`), so documents come out as they did on Debian. `01-reject-ubi-fonts.conf` rejects the Noto Sans that UBI's `fontconfig` requires: it would take `sans-serif` from DejaVu Sans. Their SBOM is `/usr/share/doc/debian-fonts.cdx.json`, an image scan does not see them
- **Non-root user**: the container runs as `appuser` (uid 1000), and also with another `--user`. Only `/opt/pandoc/logs`, its home and `/tmp` are writable, so the build compiles the bytecode of Python, the venv and `app/`
- **Pandoc** and **tectonic** binaries in container, plus Pango and Poppler for weasysvg (see Dockerfile)
- `uv sync` in the `python` stage runs with `--no-dev`: the `dev` group (ruff, ty, pre-commit) and the `test` group stay out of the image. The container structure test asserts they are absent. `--no-build` fails the build on a dependency without a wheel for the Python of `.tool-versions`: the image has no compiler
- **`GRACEFUL_SHUTDOWN_TIMEOUT`**: seconds uvicorn waits for running requests on SIGTERM (1-300, default: 30)
- **`MAX_CONCURRENT_PANDOC_CONVERSIONS`**: conversions allowed at the same time (1-100, default: 2). `run_pandoc_conversion` runs in a worker thread (`abandon_on_cancel=True`, so a shutdown drops the request instead of waiting), and the anyio `CapacityLimiter` of `get_conversion_limiter()` keeps the pandoc and tectonic processes bounded
- **Logging**: `setup_logging()` (`app/pandoc_service_application.py`) owns the logging configuration of the whole process. Every uvicorn server is started with `log_config=None`, which is what keeps uvicorn from applying its own configuration, and `configure_uvicorn_logging()` routes the uvicorn loggers into the root handlers. Never give a `uvicorn.Config` a `log_level`, and never give it a logging configuration of its own: both are applied to the uvicorn loggers of the whole process, and the metrics server used to silence the main server that way. Access logs (`uvicorn.access`) propagate at DEBUG only.
- **Shutdown on SIGTERM**: `docker stop` sends SIGTERM, `entrypoint.sh` runs the server through `exec` so the signal reaches it, uvicorn drains the requests within `GRACEFUL_SHUTDOWN_TIMEOUT`, the lifespan closes the metrics server, and the last log line is `Service shutdown complete`. Exit code 143 is the normal result: uvicorn re-raises the signal.

## API Endpoints
- `GET /health` - Health check (pandoc, tectonic, filesystem, svgRenderer)
- `GET /version` - Service version information (python, pandoc, pandocService, timestamp, svgRenderer, weasysvg, weasyprint)
- `GET /docx-template` - Download default DOCX template
- `GET /pptx-template` - Download default PPTX template
- `POST /convert/{source_format}/to/{target_format}` - General conversion (HTML sources accept a `scale_factor` query param)
- `POST /convert/{source_format}/to/docx-with-template` - DOCX with custom template (accepts `scale_factor`)
- `POST /convert/{source_format}/to/pptx-with-template` - PPTX with custom template (accepts `scale_factor`)

The template and conversion endpoints require an API key when `API_KEY` is configured (see Security Model).

Service runs on port 9082 with health checks and comprehensive logging.

## CI/CD Workflows
- **Build & Release** (`.github/workflows/ci.yml`): Tests with tox, SonarCloud analysis, Hadolint, release-please, Docker build & publish to GHCR
- **Vulnerability scan** (`.github/workflows/vulnerability-scan.yml`): grype on the image and on the SBOM of its Debian fonts, every day and on pull requests that change the `Dockerfile`; fails on a high or critical finding of the image that has a fix, and on any finding of the fonts that has one
- **Claude Code Review** (`.github/workflows/claude-code-review.yml`): Automated PR review (skips bot/fork PRs)
- **Add Issue to Project** (`.github/workflows/add-issue-to-project.yml`): Auto-adds new issues to GitHub project board
