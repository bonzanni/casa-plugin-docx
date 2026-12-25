# Vendored modules

These files are verbatim copies. Never edit them here; update them by copying
the new upstream version and recording its commit and sha256 below.

| File | Upstream path | Commit | sha256 |
|---|---|---|---|
| `casa_handoff.py` | `ha-casa-app/casa/rootfs/opt/casa/casa_handoff.py` | `5a12b2b79` | `2e33208dc382b37f71982d5e856cad89927be2529f327c7956df6ba8dd75c519` |
| `casa_broker.py` | `casa-google-signin/src/casa_google_signin/casa_broker.py` | `f9b1dd9` | `315a9dd3ccc4ae497d4ec3599ccef595dceeac0b954208f175050a01d15d414c` |

# Vendored dependencies

`server/vendor/` holds the packages of `requirements.txt` (`mcp` and
`python-docx`) with their dependencies, for CPython 3.11 on Linux x86_64
(manylinux_2_28 wheels). It was made, from the repository's root, with:

```bash
uv pip install --target server/vendor --python-version 3.11 --python-platform x86_64-manylinux_2_28 --only-binary :all: -r server/requirements.txt
rm -rf server/vendor/bin
```

There is no local patch.

| Package | Version |
|---|---|
| `annotated-types` | 0.8.0 |
| `anyio` | 4.16.0 |
| `attrs` | 26.1.0 |
| `cffi` | 2.1.1 |
| `click` | 8.5.1 |
| `cryptography` | 51.0.1 |
| `h11` | 0.16.0 |
| `httpcore2` | 2.18.2 |
| `httpx2` | 2.18.2 |
| `idna` | 3.22 |
| `jsonschema` | 4.26.0 |
| `jsonschema-specifications` | 2025.9.1 |
| `lxml` | 6.2.1 |
| `mcp` | 2.3.0 |
| `mcp-types` | 2.3.0 |
| `opentelemetry-api` | 1.46.2 |
| `pycparser` | 3.12 |
| `pydantic` | 2.14.4 |
| `pydantic_core` | 2.50.5 |
| `PyJWT` | 2.15.1 |
| `python-docx` | 1.2.0 |
| `python-multipart` | 0.0.37 |
| `referencing` | 0.37.0 |
| `rpds-py` | 2026.9.1 |
| `sse-starlette` | 4.0.2 |
| `starlette` | 1.11.2 |
| `truststore` | 0.10.5 |
| `typing-inspection` | 0.4.5 |
| `typing_extensions` | 4.16.0 |
| `uvicorn` | 0.58.0 |
