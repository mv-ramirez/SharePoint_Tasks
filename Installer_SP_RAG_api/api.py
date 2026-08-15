import os
import io
import time
import json
import base64
import logging
import requests
from contextlib import asynccontextmanager
from datetime import datetime
from urllib.parse import quote
from urllib3.util.retry import Retry
from requests.adapters import HTTPAdapter
from dotenv import load_dotenv
from docx import Document
import openpyxl
import pdfplumber
from fastapi import Depends, FastAPI, HTTPException, Query
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import StreamingResponse
from pydantic import BaseModel, Field
import uvicorn

load_dotenv()

from sentence_transformers import SentenceTransformer


# ── Logging ───────────────────────────────────────────────────────────────────

logging.basicConfig(
    level   = logging.INFO,
    format  = "%(asctime)s  %(levelname)-8s  %(name)s — %(message)s",
    datefmt = "%Y-%m-%d %H:%M:%S",
)
log = logging.getLogger("sharepoint_api")


# ── Config ────────────────────────────────────────────────────────────────────

# Model cache written to /tmp/models so it survives within a container session
# but does not bloat the app bundle pushed to BTP.
_embed_model = SentenceTransformer("all-MiniLM-L6-v2", cache_folder="/tmp/models")
_token_cache = {"token": None, "expires_at": 0}

TENANT_ID     = os.getenv("TENANT_ID")
CLIENT_ID     = os.getenv("CLIENT_ID")
CLIENT_SECRET = os.getenv("CLIENT_SECRET")
HOSTNAME      = os.getenv("HOSTNAME",      "z0y8z.sharepoint.com")
SITE_PATH     = os.getenv("SITE_PATH",     "/sites/BTP-CatalystPlatform")
DOWNLOAD_PATH = os.getenv("DOWNLOAD_PATH", "/tmp/downloads")

GRAPH_BASE = "https://graph.microsoft.com/v1.0"
SCOPE      = "https://graph.microsoft.com/.default"
TOKEN_URL  = f"https://login.microsoftonline.com/{TENANT_ID}/oauth2/v2.0/token"
URL_BASE   = f"{GRAPH_BASE}/sites/{HOSTNAME}:{SITE_PATH}"

site_id  = None
drive_id = None


# ── Auth ──────────────────────────────────────────────────────────────────────

def _getAccessToken() -> str:
    """
    Obtains an OAuth2 access token from Azure AD using the client credentials flow.
    Caches the token in memory and auto-refreshes it 60 seconds before expiry.
    Called by _headers() before every Graph API request.
    """
    if _token_cache["token"] and time.time() < _token_cache["expires_at"] - 60:
        return _token_cache["token"]
    resp = requests.post(TOKEN_URL, data={
        "grant_type":    "client_credentials",
        "client_id":     CLIENT_ID,
        "client_secret": CLIENT_SECRET,
        "scope":         SCOPE,
    })
    resp.raise_for_status()
    data = resp.json()
    _token_cache["token"]      = data["access_token"]
    _token_cache["expires_at"] = time.time() + data.get("expires_in", 3600)
    return _token_cache["token"]

def _headers() -> dict:
    """
    Returns the Authorization + Accept headers required for Microsoft Graph API calls.
    Used by every function that makes a direct requests.get/post call.
    """
    return {"Authorization": f"Bearer {_getAccessToken()}", "Accept": "application/json"}


# ── Site and Drive ────────────────────────────────────────────────────────────

def _get_SiteDrive_ID() -> tuple:
    """
    Resolves the SharePoint site ID and the default document library drive ID
    from the configured HOSTNAME and SITE_PATH env vars.
    Called once at startup in the FastAPI lifespan handler to populate the
    global site_id and drive_id used by all file listing functions.
    Returns: (site_id, drive_id)
    """
    r = requests.get(URL_BASE, headers=_headers(), timeout=15)
    r.raise_for_status()
    siteid = r.json()["id"]
    r.close()
    d = requests.get(f"{GRAPH_BASE}/sites/{siteid}/drives", headers=_headers(), timeout=15)
    d.raise_for_status()
    driveid = d.json().get("value", [])[0]["id"]
    d.close()
    return siteid, driveid


# ── Formatters ────────────────────────────────────────────────────────────────

def _fmt_size(size_bytes: int) -> str:
    """
    Converts a raw byte count into a human-readable string (e.g. 1.4 MB).
    Used in _flatten_item and _flatten_versions to format the 'size' field.
    """
    if size_bytes is None:
        return "—"
    for unit in ("B", "KB", "MB", "GB"):
        if size_bytes < 1024:
            return f"{size_bytes:.1f} {unit}"
        size_bytes /= 1024
    return f"{size_bytes:.1f} TB"


# ── Flatten helpers ───────────────────────────────────────────────────────────

def _flatten_item(item: dict) -> dict:
    """
    Transforms a raw Microsoft Graph drive item into a clean, flat dict.
    Constructs the BaseURL (direct download URL) and versionURL from the item's
    path and ID. Called by _get_root_files and _get_all_files for every item
    returned by the delta API.
    """
    ref      = item.get("parentReference", {})
    raw_path = ref.get("path", "")
    path     = raw_path.split(":")

    item_id     = item.get("id", "")
    item_name   = item.get("name", "")
    folder_path = path[1] if len(path) > 1 else ""
    dPath       = "/".join(quote(seg, safe="") for seg in f"{folder_path}/{item_name}".split("/"))
    basePath    = f"{GRAPH_BASE}{path[0]}:{dPath}:/content"

    return {
        "id":                 item_id,
        "name":               item_name,
        "type":               "Folder" if "folder" in item else item.get("file", {}).get("mimeType", "file"),
        "extension":          item.get("file", {}).get("fileExtension"),
        "size":               _fmt_size(item.get("size")),
        "size_bytes":         item.get("size"),
        "last_modified_date": item.get("lastModifiedDateTime", ""),
        "created_date":       item.get("createdDateTime", ""),
        "created_by":         item.get("createdBy", {}).get("user", {}).get("displayName", ""),
        "email_created_by":   item.get("createdBy", {}).get("user", {}).get("email", ""),
        "modified_by":        item.get("lastModifiedBy", {}).get("user", {}).get("displayName", ""),
        "email_modified_by":  item.get("lastModifiedBy", {}).get("user", {}).get("email", ""),
        "web_url":            item.get("webUrl", ""),
        "child_count":        item.get("folder", {}).get("childCount") if "folder" in item else None,
        "doc_path":           dPath,
        "versionURL":         f"{GRAPH_BASE}/drives/{drive_id}/items/{item_id}/versions",
        "BaseURL":            basePath,
        "shared":             item.get("shared", {}).get("scope", ""),
    }


def _flatten_versions(item: dict) -> dict:
    """
    Transforms a raw Graph API version entry into a flat dict.
    Called by _get_item_versions for each version in the version history list.
    """
    return {
        "version_id":           item.get("id"),
        "fileSize":             _fmt_size(item.get("size")),
        "size":                 item.get("size"),
        "lastModifiedDateTime": item.get("lastModifiedDateTime"),
        "lastmodified_by":      item.get("lastModifiedBy", {}).get("user", {}).get("email"),
        "download_url":         item.get("@microsoft.graph.downloadUrl"),
    }


# ── Session ───────────────────────────────────────────────────────────────────

def _build_session() -> requests.Session:
    """
    Creates a requests.Session with automatic retry on throttling (429) and
    transient server errors (500/502/503/504), with exponential backoff.
    Used by _get_item_versions to handle Graph API rate limits gracefully.
    """
    session = requests.Session()
    retry   = Retry(
        total            = 3,
        backoff_factor   = 2,
        status_forcelist = [429, 500, 502, 503, 504],
    )
    session.mount("https://", HTTPAdapter(max_retries=retry))
    session.headers.update(_headers())
    return session


# ── Version fetcher ───────────────────────────────────────────────────────────

def _get_item_versions(id: str) -> list:
    """
    Fetches the full version history for a single drive item by its ID.
    Returns a list of flattened version dicts, each annotated with item_id
    and version_count. Called by _get_root_files_with_versions for every file.
    Silently skips items that time out or return HTTP errors.
    """
    rURL  = f"{GRAPH_BASE}/drives/{drive_id}/items/{id}/versions"
    rlist = []
    try:
        with _build_session() as session:
            res = session.get(rURL, timeout=(15, 120))
            res.raise_for_status()
            rlist = res.json().get("value", [])
            res.close()
            rlist = [_flatten_versions(x) for x in rlist]
            for x in rlist:
                x["item_id"]       = id
                x["version_count"] = len(rlist)
    except requests.exceptions.ReadTimeout:
        print(f"[TIMEOUT] item {id} — skipping")
    except requests.exceptions.HTTPError as e:
        print(f"[HTTP ERROR] item {id} — {e.response.status_code}")
    except Exception as e:
        print(f"[ERROR] item {id} — {e}")
    return rlist


# ── File listers ──────────────────────────────────────────────────────────────

def _get_root_files() -> list:
    """
    Lists all non-folder files at the root of the SharePoint document library
    using the Graph API delta endpoint. Skips the first item (the root folder
    itself). Used by GET /files and as the base for _get_root_files_with_versions.
    """
    URLBase = f"{GRAPH_BASE}/drives/{drive_id}/root/delta"
    resp    = requests.get(URLBase, headers=_headers(), timeout=(15, 60))
    resp.raise_for_status()
    ddx = resp.json().get("value", [])
    resp.close()
    result = []
    for f in ddx[1:]:
        flat = _flatten_item(f)
        if flat["type"] != "Folder":
            result.append(flat)
    return result


def _get_all_files(src: str) -> list:
    """
    Lists all non-folder files under a specific subfolder path using the delta
    endpoint. The src argument is a relative path such as /Documents/Reports.
    Used by GET /files/all when a path query parameter is provided.
    """
    URLBase = f"{GRAPH_BASE}/drives/{drive_id}/root{src}:/delta"
    resp    = requests.get(URLBase, headers=_headers(), timeout=(15, 60))
    resp.raise_for_status()
    ddx = resp.json().get("value", [])
    resp.close()
    result = []
    for f in ddx:
        flat = _flatten_item(f)
        if flat["type"] != "Folder":
            result.append(flat)
    return result


def _get_root_files_with_versions(delay: float = 1.0) -> list:
    """
    Lists all root files and fetches the full version history for each one.
    Sleeps `delay` seconds between version requests to stay within Graph API
    throttle limits. Each file dict is annotated with version_count and
    versions_list. Used by GET /files/versions, GET /vectorize, and POST /pipeline.
    """
    root_files = _get_root_files()
    total      = len(root_files)
    jdata      = []

    print(f"Found {total} files. Fetching versions...")

    for i, x in enumerate(root_files, start=1):
        file_id  = x.get("id")
        doc_path = x.get("doc_path")
        print(f"  [{i}/{total}] {doc_path}")

        ver_list           = _get_item_versions(file_id)
        x["version_count"] = len(ver_list)
        x["versions_list"] = ver_list
        jdata.append(x)

        if i < total:
            time.sleep(delay)

    print(f"Done. {total} files processed.")
    return jdata


# ── JSON writers ──────────────────────────────────────────────────────────────

def _write_to_json(data: list, path: str = None) -> None:
    """
    Appends records to a JSONL file (one JSON object per line, no wrapping array).
    Used by _download_file_content to log raw base64 chunks as they are received.
    """
    if path:
        with open(path, "a", encoding="utf-8") as fh:
            for record in data:
                fh.write(json.dumps(record, ensure_ascii=False) + "\n")
        print(f"\n{len(data)} records written to {path}")


def _write_to_json_array_indent(data: list, path: str) -> None:
    """
    Writes a list as a pretty-printed JSON array, overwriting the file each time.
    Used at the end of /vectorize and /pipeline to persist the final output JSONs.
    """
    with open(path, "w", encoding="utf-8") as fh:
        json.dump(data, fh, indent=2, ensure_ascii=False)
    print(f"\n{len(data)} records written to {path}")


def _write_to_json_array(data: list | dict, path: str) -> None:
    """
    Reads an existing JSON array file (if present), merges the new data into it,
    and rewrites the file. Supports both list and single-dict inputs.
    Use this when you need to accumulate records across multiple calls
    rather than overwriting the file each time.
    """
    if os.path.exists(path):
        with open(path, "r", encoding="utf-8") as fh:
            existing = json.load(fh)
    else:
        existing = []

    if isinstance(data, list):
        existing.extend(data)
    else:
        existing.append(data)

    with open(path, "w", encoding="utf-8") as fh:
        fh.write("[\n")
        for i, record in enumerate(existing):
            fh.write(json.dumps(record, ensure_ascii=False))
            if i < len(existing) - 1:
                fh.write(",\n")
        fh.write("\n]")

    print(f"\n{len(existing)} records in {path}")


# ── Chunk JSONL reader ────────────────────────────────────────────────────────

def _read_chunks_from_jsonl(path: str, filename: str) -> list:
    """
    Reads the JSONL written by _download_file_content and returns all chunk
    records matching the given filename. Each line is a JSON object; lines that
    don't parse or don't match are silently skipped.
    """
    chunks = []
    try:
        with open(path, encoding="utf-8") as fh:
            for line in fh:
                line = line.strip()
                if not line:
                    continue
                try:
                    record = json.loads(line)
                    if record.get("filename") == filename:
                        chunks.append(record)
                except json.JSONDecodeError:
                    continue
    except FileNotFoundError:
        pass
    return chunks


# ── File downloader (bytes + base64 chunks) ───────────────────────────────────

def _download_file_content(item: dict, save_dir: str = None) -> bytes:
    """
    Downloads a SharePoint file in streaming 8 KB chunks using the BaseURL
    from a flattened item dict. Each chunk is base64-encoded and optionally
    logged to a JSONL file. Assembles and returns the full file as bytes.
    If save_dir is provided, also writes the file to disk.
    Used by POST /download to stream a single file back to the caller.
    """
    url       = item.get("BaseURL")
    file_name = item.get("name")

    if not url:
        return b""

    if save_dir:
        os.makedirs(save_dir, exist_ok=True)
        json_path = os.path.join(save_dir, "files_list_chunk.json")
        if not os.path.exists(json_path):
            with open(json_path, "w"):
                pass

    print(f"Downloading: {file_name} ({item.get('size', '—')})")

    try:
        chunks = []
        with requests.get(url, headers=_headers(), stream=True, timeout=(15, 120)) as r:
            r.raise_for_status()
            for i, chunk in enumerate(r.iter_content(chunk_size=8192), start=1):
                if chunk:
                    chunks.append(chunk)
                    encoded    = base64.b64encode(chunk).decode("utf-8")
                    chunk_list = [{
                        "item_id":        item.get("id"),
                        "filename":       item.get("name"),
                        "chunk_datetime": datetime.now().isoformat(),
                        "chunk_size":     len(chunk),
                        "chunk_id":       i,
                        "chunk_data":     encoded,
                    }]
                    _write_to_json(chunk_list, path=os.path.join(save_dir, "files_list_chunk.json") if save_dir else None)
                    print(f"  chunk [{i}]: {len(chunk)} bytes | {encoded[:20]}...")

        total_chunks = len(chunks)
        content      = b"".join(chunks)
        print(f"  Downloaded {len(content) / 1024:.1f} KB  ({total_chunks} chunks)")

        if save_dir:
            save_path = os.path.join(save_dir, file_name)
            with open(save_path, "wb") as f:
                f.write(content)
            print(f"  Saved to: {save_path}")

        return content

    except requests.exceptions.ReadTimeout:
        print(f"[TIMEOUT] {file_name} — skipping")
    except requests.exceptions.HTTPError as e:
        print(f"[HTTP ERROR] {file_name} — {e.response.status_code}")
    except Exception as e:
        print(f"[ERROR] {file_name} — {e}")
    return b""


# ── Chunk rebuilder ───────────────────────────────────────────────────────────

def _rebuild_file(chunks: list, save_dir: str = None) -> bytes:
    """
    Reassembles a file from a list of base64-encoded chunk dicts produced by
    _download_file_content. Sorts by chunk_id, decodes each chunk, and joins
    them into the original file bytes. Optionally saves to disk.
    Used by POST /rebuild to reconstruct a file from stored chunk records.
    """
    if not chunks:
        print("[ERROR] No chunks provided")
        return b""

    try:
        sorted_chunks = sorted(chunks, key=lambda x: x.get("chunk_id", 0))
        file_name     = sorted_chunks[0].get("filename")
        total         = len(sorted_chunks)

        print(f"Rebuilding: {file_name} ({total} chunks)")

        decoded = []
        for c in sorted_chunks:
            chunk_id = c.get("chunk_id")
            original = base64.b64decode(c.get("chunk_data", "").encode("utf-8"))
            decoded.append(original)
            print(f"  chunk [{chunk_id}]: {len(original)} bytes decoded")

        content = b"".join(decoded)
        print(f"  Rebuilt {len(content) / 1024:.1f} KB from {total} chunks")

        if save_dir:
            os.makedirs(save_dir, exist_ok=True)
            save_path = os.path.join(save_dir, file_name)
            with open(save_path, "wb") as f:
                f.write(content)
            print(f"  Saved to: {save_path}")

        return content

    except Exception as e:
        print(f"[ERROR] Rebuild failed — {e}")
        return b""


# ── RAG: text extraction, chunking, vectorization ────────────────────────────

def _extract_text(content: bytes, filename: str) -> str:
    """
    Extracts plain text from the bytes of a docx, xlsx, or pdf file.
    docx: joins all non-empty paragraph texts.
    xlsx: joins all non-empty cell values across all sheets using | as separator.
    pdf: extracts text from every page via pdfplumber.
    Called by _download_and_vectorize before chunking each downloaded file.
    Returns an empty string for unsupported file types or on extraction failure.
    """
    ext = filename.rsplit(".", 1)[-1].lower()
    try:
        if ext == "docx":
            doc = Document(io.BytesIO(content))
            return "\n".join(p.text for p in doc.paragraphs if p.text.strip())

        elif ext == "xlsx":
            wb    = openpyxl.load_workbook(io.BytesIO(content), read_only=True)
            lines = []
            for sheet in wb.worksheets:
                for row in sheet.iter_rows(values_only=True):
                    line = " | ".join(str(c) for c in row if c is not None)
                    if line.strip():
                        lines.append(line)
            return "\n".join(lines)

        elif ext == "pdf":
            text = []
            with pdfplumber.open(io.BytesIO(content)) as pdf:
                for page in pdf.pages:
                    text.append(page.extract_text() or "")
            return "\n".join(text)

    except Exception as e:
        print(f"[ERROR] Text extraction failed for {filename} — {e}")
    return ""


def _semantic_chunks(text: str, max_tokens: int = 512) -> list:
    """
    Splits text into semantic chunks by accumulating paragraphs up to a
    character budget (max_tokens * 4 chars). Starts a new chunk when adding
    the next paragraph would exceed the budget. Called by _download_and_vectorize
    before generating embeddings to keep each chunk within the model's context window.
    """
    max_chars  = max_tokens * 4
    paragraphs = [p.strip() for p in text.split("\n") if p.strip()]
    chunks     = []
    current    = []
    length     = 0

    for para in paragraphs:
        if length + len(para) > max_chars and current:
            chunks.append("\n".join(current))
            current = []
            length  = 0
        current.append(para)
        length += len(para)

    if current:
        chunks.append("\n".join(current))

    return chunks


def _download_and_vectorize(items: list[dict]) -> tuple[list, list]:
    """
    Core RAG pipeline: for each item, downloads the file, extracts text,
    splits it into semantic chunks, and generates a vector embedding per chunk
    using the all-MiniLM-L6-v2 sentence transformer model.

    Returns two lists:
      sharepoint_data — flat list, one record per chunk (ideal for vector DB insertion).
                        Each record contains item_id, filename, raw_chunks, chunk_id,
                        chunk_data (text), vector_id, and vector_data (embedding).
      all_items       — one record per file with all chunks and vectors grouped together
                        alongside the original item metadata.

    Files that fail to download or yield no text are silently skipped.
    Called by GET /vectorize, POST /vectorize, and POST /pipeline.
    """
    sharepoint_data = []
    all_items       = []

    for idx, item in enumerate(items, start=1):
        url      = item.get("BaseURL")
        filename = item.get("name", "")
        item_id  = item.get("id")

        print(f"[{idx}/{len(items)}] Downloading: {filename} ({item.get('size', '—')})")

        if not url:
            print(f"  [ERROR] No BaseURL — skipping")
            continue

        try:
            raw_chunks = []
            with requests.get(url, headers=_headers(), stream=True, timeout=(15, 120)) as r:
                r.raise_for_status()
                for i, chunk in enumerate(r.iter_content(chunk_size=8192), start=1):
                    if chunk:
                        encoded = base64.b64encode(chunk).decode("utf-8")
                        raw_chunks.append({
                            "chunk_id":   i,
                            "chunk_size": len(chunk),
                            "chunk_data": encoded,
                        })
                content = b"".join(
                    base64.b64decode(c["chunk_data"]) for c in raw_chunks
                )
            print(f"  Downloaded {len(content) / 1024:.1f} KB ({len(raw_chunks)} raw chunks)")

        except requests.exceptions.ReadTimeout:
            print(f"  [TIMEOUT] — skipping")
            continue
        except requests.exceptions.HTTPError as e:
            print(f"  [HTTP ERROR] {e.response.status_code} — {e.response.text}")
            continue
        except Exception as e:
            print(f"  [ERROR] {e}")
            continue

        text = _extract_text(content, filename)
        if not text.strip():
            print(f"  [SKIP] No text extracted")
            continue

        chunks = _semantic_chunks(text, max_tokens=512)
        print(f"  Chunking → {len(chunks)} semantic chunks")

        item_chunks  = []
        item_vectors = []

        for i, chunk_text in enumerate(chunks, start=1):
            embedding = _embed_model.encode(chunk_text).tolist()

            sharepoint_data.append({
                "item_id":     item_id,
                "filename":    filename,
                "raw_chunks":  raw_chunks,
                "chunk_id":    i,
                "chunk_data":  chunk_text,
                "vector_id":   i,
                "vector_data": embedding,
            })

            item_chunks.append({"chunk_id": i, "chunk_data": chunk_text})
            item_vectors.append({"vector_id": i, "vector_data": embedding})

        all_items.append({
            **item,
            "raw_chunks": raw_chunks,
            "chunks":     item_chunks,
            "vectors":    item_vectors,
        })

        print(f"  {len(chunks)} chunks vectorized ({len(chunks[-1]) if chunks else 0} chars last)")

    print(f"\n[BATCH COMPLETE] {len(sharepoint_data)} chunk records, {len(all_items)} item records.")
    return sharepoint_data, all_items


# ── Lifespan ──────────────────────────────────────────────────────────────────

@asynccontextmanager
async def lifespan(app: FastAPI):
    """
    FastAPI lifespan handler. Runs once on startup before the server accepts
    requests, and once on shutdown. Calls _get_SiteDrive_ID() to populate the
    global site_id and drive_id that all file-listing functions depend on.
    If the SharePoint connection fails, the server exits before becoming ready.
    """
    global site_id, drive_id
    log.info("Connecting to SharePoint...")
    try:
        site_id, drive_id = _get_SiteDrive_ID()
        log.info(f"Connected — site_id={site_id}  drive_id={drive_id}")
    except Exception as e:
        log.error(f"SharePoint init failed: {e}")
        raise
    yield
    log.info("Shutdown complete.")


# ── App ───────────────────────────────────────────────────────────────────────

app = FastAPI(
    title       = "SharePoint RAG API",
    version     = "1.0.0",
    description = "Fetch, download, vectorize, and rebuild SharePoint documents.",
    lifespan    = lifespan,
)

app.add_middleware(
    CORSMiddleware,
    allow_origins  = ["*"],
    allow_methods  = ["*"],
    allow_headers  = ["*"],
)


# ── Dependency ────────────────────────────────────────────────────────────────

def require_connection():
    """
    FastAPI dependency injected into routes that call SharePoint.
    Returns HTTP 503 if drive_id is still None, which means the lifespan
    startup hasn't completed or failed silently.
    """
    if drive_id is None:
        raise HTTPException(status_code=503, detail="SharePoint connection not ready")


# ── Models ────────────────────────────────────────────────────────────────────

class VectorizeRequest(BaseModel):
    items:    list[dict] | None = Field(None,  description="Items to vectorize. Omit to auto-fetch root files with versions.")
    save_dir: str        | None = Field(None,  description="Output directory. Defaults to DOWNLOAD_PATH/<YYYYMMDD>.")

class VectorizeResponse(BaseModel):
    count_chunks: int
    count_files:  int
    files_only:   list[dict]
    all_data:     list[dict]
    saved_to:     list[str]

class PipelineRequest(BaseModel):
    save_dir: str | None = Field(None, description="Output directory. Defaults to DOWNLOAD_PATH/<YYYYMMDD>.")
    delay:    float      = Field(1.0,  ge=0.0, le=10.0, description="Seconds between version requests.")

class PipelineResponse(BaseModel):
    count_root_files: int
    count_chunks:     int
    count_files:      int
    root_files:       list[dict]
    files_only:       list[dict]
    all_data:         list[dict]
    saved_to:         list[str]

class DownloadRequest(BaseModel):
    item:     dict
    save_dir: str | None = None

class RebuildRequest(BaseModel):
    chunks:   list[dict]
    save_dir: str | None = None


# ── Routes ────────────────────────────────────────────────────────────────────

@app.get("/health", tags=["system"])
def health():
    """Returns API status and the connected SharePoint site and drive IDs."""
    return {"status": "ok", "site_id": site_id, "drive_id": drive_id}


@app.get("/files", dependencies=[Depends(require_connection)], tags=["files"])
def list_files():
    """Returns all non-folder files at the root of the SharePoint drive. No version history."""
    try:
        return _get_root_files()
    except requests.HTTPError as e:
        raise HTTPException(status_code=e.response.status_code, detail=str(e))
    except Exception as e:
        raise HTTPException(status_code=500, detail=str(e))


@app.get("/files/versions", dependencies=[Depends(require_connection)], tags=["files"])
def list_files_with_versions(
    delay: float = Query(1.0, ge=0.0, le=10.0, description="Seconds between version requests"),
):
    """Returns all root files with full version history for each file."""
    try:
        return _get_root_files_with_versions(delay=delay)
    except requests.HTTPError as e:
        raise HTTPException(status_code=e.response.status_code, detail=str(e))
    except Exception as e:
        raise HTTPException(status_code=500, detail=str(e))


@app.get("/files/all", dependencies=[Depends(require_connection)], tags=["files"])
def list_all_files(
    path: str = Query("", description="Relative path from drive root, e.g. /Documents/Subfolder. Omit for root."),
):
    """
    Returns all non-folder files under the given path.
    Falls back to root files when no path is provided.
    """
    try:
        return _get_root_files() if not path else _get_all_files(path)
    except requests.HTTPError as e:
        raise HTTPException(status_code=e.response.status_code, detail=str(e))
    except Exception as e:
        raise HTTPException(status_code=500, detail=str(e))


@app.get(
    "/vectorize",
    response_model = PipelineResponse,
    dependencies   = [Depends(require_connection)],
    tags           = ["rag"],
    summary        = "Fetch all root files, download, and vectorize in one call",
)
def get_vectorize(
    save_dir: str   | None = Query(None, description="Output directory. Defaults to DOWNLOAD_PATH/<YYYYMMDD>."),
    delay:    float        = Query(1.0,  ge=0.0, le=10.0, description="Seconds between version requests."),
):
    """
    Full pipeline as a GET endpoint: fetches root files with versions, downloads
    each file, extracts text, chunks, and vectorizes. Saves three output JSONs
    (files_only, all_data, root_data) and returns all results in the response.
    Set a long client timeout — this is synchronous and proportional to library size.
    """
    log.info("GET /vectorize — fetching root files with versions")
    try:
        root_files = _get_root_files_with_versions(delay=delay)
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Failed to fetch root files: {e}")

    if not root_files:
        raise HTTPException(status_code=404, detail="No files found in SharePoint root")

    try:
        files_only, all_data = _download_and_vectorize(root_files)
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Vectorization failed: {e}")

    active_dir  = datetime.now().strftime("%Y%m%d")
    save_dir    = save_dir or os.path.join(DOWNLOAD_PATH, active_dir)
    os.makedirs(save_dir, exist_ok=True)

    path_chunks = os.path.join(save_dir, f"sharepoint_files_only_{active_dir}.json")
    path_all    = os.path.join(save_dir, f"sharepoint_all_data_{active_dir}.json")
    path_root   = os.path.join(save_dir, f"sharepoint_root_data_{active_dir}.json")
    _write_to_json_array_indent(files_only, path=path_chunks)
    _write_to_json_array_indent(all_data,   path=path_all)
    _write_to_json_array_indent(root_files, path=path_root)

    log.info(f"GET /vectorize complete — {len(root_files)} files, {len(files_only)} chunks → {save_dir}")

    return PipelineResponse(
        count_root_files = len(root_files),
        count_chunks     = len(files_only),
        count_files      = len(all_data),
        root_files       = root_files,
        files_only       = files_only,
        all_data         = all_data,
        saved_to         = [path_chunks, path_all, path_root],
    )


@app.post(
    "/vectorize",
    response_model = VectorizeResponse,
    dependencies   = [Depends(require_connection)],
    tags           = ["rag"],
    summary        = "Download and vectorize a supplied list of items (POST with body)",
)
def vectorize(req: VectorizeRequest):
    """
    Vectorizes a caller-supplied list of items. If no items are provided,
    auto-fetches root files with versions before vectorizing. Saves two output
    JSONs (files_only, all_data) and returns all results in the response.
    Use this when you already have a file list from GET /files or GET /files/versions
    and want to vectorize a subset.
    """
    items = req.items or []

    if not items:
        log.info("No items supplied — fetching root files with versions")
        try:
            items = _get_root_files_with_versions()
        except Exception as e:
            raise HTTPException(status_code=500, detail=f"Failed to fetch root files: {e}")

    if not items:
        raise HTTPException(status_code=404, detail="No files found to vectorize")

    try:
        files_only, all_data = _download_and_vectorize(items)
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Vectorization failed: {e}")

    active_dir  = datetime.now().strftime("%Y%m%d")
    save_dir    = req.save_dir or os.path.join(DOWNLOAD_PATH, active_dir)
    os.makedirs(save_dir, exist_ok=True)

    path_chunks = os.path.join(save_dir, f"sharepoint_files_only_{active_dir}.json")
    path_all    = os.path.join(save_dir, f"sharepoint_all_data_{active_dir}.json")
    _write_to_json_array_indent(files_only, path=path_chunks)
    _write_to_json_array_indent(all_data,   path=path_all)

    log.info(f"Vectorize complete — {len(files_only)} chunks, {len(all_data)} files → {save_dir}")

    return VectorizeResponse(
        count_chunks = len(files_only),
        count_files  = len(all_data),
        files_only   = files_only,
        all_data     = all_data,
        saved_to     = [path_chunks, path_all],
    )


@app.post(
    "/pipeline",
    response_model = PipelineResponse,
    dependencies   = [Depends(require_connection)],
    tags           = ["rag"],
    summary        = "Full pipeline: fetch root files → download → vectorize → save all three JSONs",
)
def pipeline(req: PipelineRequest = PipelineRequest()):
    """
    Runs the complete end-to-end pipeline in a single call: fetches root files
    with version history, downloads and vectorizes every file, then saves all
    three output JSONs (files_only, all_data, root_data). Equivalent to running
    the original SharePoint_to_Hana.py script but triggered via HTTP POST.
    Accepts optional save_dir and delay parameters in the request body.
    """
    log.info("Pipeline started — fetching root files with versions")
    try:
        root_files = _get_root_files_with_versions(delay=req.delay)
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Failed to fetch root files: {e}")

    if not root_files:
        raise HTTPException(status_code=404, detail="No files found in SharePoint root")

    try:
        files_only, all_data = _download_and_vectorize(root_files)
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Vectorization failed: {e}")

    active_dir     = datetime.now().strftime("%Y%m%d")
    save_dir       = req.save_dir or os.path.join(DOWNLOAD_PATH, active_dir)
    os.makedirs(save_dir, exist_ok=True)

    path_chunks    = os.path.join(save_dir, f"sharepoint_files_only_{active_dir}.json")
    path_all       = os.path.join(save_dir, f"sharepoint_all_data_{active_dir}.json")
    path_root      = os.path.join(save_dir, f"sharepoint_root_data_{active_dir}.json")
    _write_to_json_array_indent(files_only,  path=path_chunks)
    _write_to_json_array_indent(all_data,    path=path_all)
    _write_to_json_array_indent(root_files,  path=path_root)

    log.info(f"Pipeline complete — {len(root_files)} files, {len(files_only)} chunks → {save_dir}")

    return PipelineResponse(
        count_root_files = len(root_files),
        count_chunks     = len(files_only),
        count_files      = len(all_data),
        root_files       = root_files,
        files_only       = files_only,
        all_data         = all_data,
        saved_to         = [path_chunks, path_all, path_root],
    )


@app.post("/download", dependencies=[Depends(require_connection)], tags=["files"])
def download_file(req: DownloadRequest):
    """
    Downloads a single SharePoint file using its item dict (from GET /files or similar)
    and streams the raw bytes back to the caller as an octet-stream attachment.
    Optionally saves the file to save_dir on the server at the same time.
    """
    content = _download_file_content(req.item, save_dir=req.save_dir)
    if not content:
        raise HTTPException(status_code=404, detail="File not found or download failed")
    filename = req.item.get("name", "file")
    return StreamingResponse(
        io.BytesIO(content),
        media_type = "application/octet-stream",
        headers    = {"Content-Disposition": f'attachment; filename="{filename}"'},
    )


@app.get("/rebuild", tags=["files"])
def rebuild_file_get(
    filename: str        = Query(...,  description="Filename to rebuild, e.g. report.pdf"),
    save_dir: str | None = Query(None, description="Directory containing files_list_chunk.json. Defaults to DOWNLOAD_PATH/<today>."),
):
    """
    Reconstructs a previously downloaded file from the chunk records saved by
    POST /download. Reads files_list_chunk.json in save_dir, filters to the
    requested filename, reassembles the bytes, and streams the file back.
    Use this when you want to re-serve a file without hitting SharePoint again.
    """
    active_dir = datetime.now().strftime("%Y%m%d")
    resolved   = save_dir or os.path.join(DOWNLOAD_PATH, active_dir)
    chunk_path = os.path.join(resolved, "files_list_chunk.json")

    chunks = _read_chunks_from_jsonl(chunk_path, filename)
    if not chunks:
        raise HTTPException(
            status_code = 404,
            detail      = f"No chunks found for '{filename}' in {chunk_path}",
        )

    content = _rebuild_file(chunks, save_dir=save_dir)
    if not content:
        raise HTTPException(status_code=400, detail="Rebuild failed — check chunk data")

    return StreamingResponse(
        io.BytesIO(content),
        media_type = "application/octet-stream",
        headers    = {"Content-Disposition": f'attachment; filename="{filename}"'},
    )


@app.post("/rebuild", tags=["files"])
def rebuild_file(req: RebuildRequest):
    """
    Reassembles a file from a list of base64-encoded chunk dicts and streams the
    reconstructed bytes back to the caller. The chunks must be in the format
    produced by _download_file_content (with chunk_id, chunk_data, filename fields).
    Optionally saves the rebuilt file to save_dir on the server.
    """
    if not req.chunks:
        raise HTTPException(status_code=422, detail="chunks list is empty")
    content = _rebuild_file(req.chunks, save_dir=req.save_dir)
    if not content:
        raise HTTPException(status_code=400, detail="Rebuild failed — check chunk data")
    filename = req.chunks[0].get("filename", "file")
    return StreamingResponse(
        io.BytesIO(content),
        media_type = "application/octet-stream",
        headers    = {"Content-Disposition": f'attachment; filename="{filename}"'},
    )


# ── Entry point ───────────────────────────────────────────────────────────────

if __name__ == "__main__":
    port = int(os.getenv("PORT", 8000))
    uvicorn.run("api:app", host="0.0.0.0", port=port, reload=False)
