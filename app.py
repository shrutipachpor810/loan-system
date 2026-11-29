import os, re, shutil, tempfile, threading, time
from concurrent.futures import ThreadPoolExecutor, as_completed
from pathlib import Path

import requests
from requests.adapters import HTTPAdapter
from urllib3.util.retry import Retry
import streamlit as st
from dotenv import load_dotenv

import pipeline as P

load_dotenv()
st.set_page_config(page_title="Loan Document Extractor", layout="centered")
st.title("Loan Document Extractor")
st.write("Secrets found:", list(st.secrets.keys()))

# Streamlit Cloud: copy keys from Secrets into environment variables
try:
    for _k in ("GEMINI_API_KEY", "GOOGLE_DRIVE_API_KEY", "GEMINI_MODEL",
               "GEMINI_WORKERS", "DRIVE_WORKERS", "GEMINI_PASSES", "GEMINI_MIN_INTERVAL"):
        if _k in st.secrets and not os.getenv(_k):
            os.environ[_k] = str(st.secrets[_k])
except Exception:
    pass  # no secrets file when running locally


def _env(name: str, default: str = "") -> str:
    """Read a setting and strip stray spaces/quotes (common when pasting keys)."""
    return (os.getenv(name) or default).strip().strip('"').strip("'")


api_key = _env("GEMINI_API_KEY")
if not api_key:
    st.error("GEMINI_API_KEY not found. Add it in the app's Settings -> Secrets "
             "(or in the .env file when running locally).")
    st.stop()
drive_key = _env("GOOGLE_DRIVE_API_KEY")
model = _env("GEMINI_MODEL", "gemini-3.5-flash")
workers = int(_env("GEMINI_WORKERS", "4"))
dl_workers = int(_env("DRIVE_WORKERS", "4"))   # lower = more stable on flaky networks
fields = P.load_fields(_env("FIELDS_FILE", "fields.xlsx"))
st.caption(f"{len(fields)} fields loaded | model: {model} | max {P.MAX_FILES} files per run")

DRIVE_API = "https://www.googleapis.com/drive/v3/files"
FOLDER_MIME = "application/vnd.google-apps.folder"
COMPRESS_OVER = 1 * 1024 * 1024   # compress files larger than 1 MB
IMG_MAX_SIDE = 2000               # px, longest side after compression
IMG_QUALITY = 75                  # JPEG quality
MAX_ATTEMPTS = 5
SUPPORTED_EXT = {e.lower() for e in P.SUPPORTED}


# ---------------------------------------------------------------- compression
def compress_file(path: Path) -> Path:
    """Compress a file if it is > 1 MB. Returns the (possibly new) path. Never raises."""
    try:
        if path.stat().st_size <= COMPRESS_OVER:
            return path
        ext = path.suffix.lower()
        if ext in (".jpg", ".jpeg", ".png", ".webp"):
            return _compress_image(path)
        if ext == ".pdf":
            return _compress_pdf(path)
    except Exception:
        pass
    return path


def _compress_image(path: Path) -> Path:
    from PIL import Image, ImageOps
    original_size = path.stat().st_size
    tmp = path.with_name(path.name + ".tmpcomp")
    with Image.open(path) as im:
        im = ImageOps.exif_transpose(im)
        im.thumbnail((IMG_MAX_SIDE, IMG_MAX_SIDE))
        has_alpha = im.mode in ("RGBA", "LA") or "transparency" in im.info
        if path.suffix.lower() == ".png" and has_alpha:
            im.save(tmp, format="PNG", optimize=True)
            new_path = path
        else:
            im.convert("RGB").save(tmp, format="JPEG", quality=IMG_QUALITY, optimize=True)
            new_path = path if path.suffix.lower() in (".jpg", ".jpeg") else path.with_suffix(".jpg")
    if tmp.stat().st_size < original_size:
        if new_path != path:
            path.unlink()
        os.replace(tmp, new_path)
        return new_path
    tmp.unlink(missing_ok=True)
    return path


def _compress_pdf(path: Path) -> Path:
    try:
        import pymupdf as fitz  # newer PyMuPDF
    except ImportError:
        import fitz             # older PyMuPDF
    original_size = path.stat().st_size
    tmp = path.with_name(path.name + ".tmpcomp")
    doc = fitz.open(path)
    try:
        try:
            doc.rewrite_images(dpi_threshold=150, dpi_target=110, quality=60)
        except Exception:
            pass
        doc.save(tmp, garbage=4, deflate=True, clean=True)
    finally:
        doc.close()
    if tmp.stat().st_size < original_size:
        os.replace(tmp, path)
    else:
        tmp.unlink(missing_ok=True)
    return path


def compress_dir(directory: str) -> tuple[int, int]:
    """Compress all big files in a directory in parallel. Returns (before_bytes, after_bytes)."""
    files = [p for p in Path(directory).iterdir() if p.is_file()]
    before = sum(p.stat().st_size for p in files)
    big = [p for p in files if p.stat().st_size > COMPRESS_OVER]
    with ThreadPoolExecutor(max_workers=min(4, os.cpu_count() or 2)) as ex:
        list(ex.map(compress_file, big))
    after = sum(p.stat().st_size for p in Path(directory).iterdir() if p.is_file())
    return before, after


# ------------------------------------------------------- resilient HTTP layer
_local = threading.local()


def new_session() -> requests.Session:
    s = requests.Session()
    retry = Retry(total=4, connect=4, read=4, backoff_factor=1.5,
                  status_forcelist=[429, 500, 502, 503, 504], allowed_methods=["GET"])
    adapter = HTTPAdapter(max_retries=retry, pool_connections=dl_workers + 2, pool_maxsize=dl_workers + 2)
    s.mount("https://", adapter)
    s.mount("http://", adapter)
    return s


def get_session(fresh: bool = False) -> requests.Session:
    """One session per thread; recreate it after a connection failure."""
    if fresh or not hasattr(_local, "s"):
        if hasattr(_local, "s"):
            try:
                _local.s.close()
            except Exception:
                pass
        _local.s = new_session()
    return _local.s


def api_get_json(params: dict) -> dict:
    last = None
    for attempt in range(MAX_ATTEMPTS):
        try:
            r = get_session(fresh=attempt > 0).get(DRIVE_API, params=params, timeout=(15, 60))
            if r.status_code == 200:
                return r.json()
            try:
                msg = r.json()["error"]["message"]
            except Exception:
                msg = r.text[:300]
            if r.status_code in (400, 401, 403, 404):   # not worth retrying
                raise RuntimeError(f"Drive API error {r.status_code}: {msg}")
            last = RuntimeError(f"Drive API error {r.status_code}: {msg}")
        except RuntimeError:
            raise
        except requests.exceptions.RequestException as e:
            last = e
        time.sleep(1.5 * (attempt + 1))
    raise RuntimeError(f"Could not reach Google Drive after {MAX_ATTEMPTS} attempts: {last}")


# --------------------------------------------------------------- Google Drive
def extract_folder_id(url: str) -> str:
    url = url.strip()
    m = re.search(r"/folders/([A-Za-z0-9_-]+)", url) or re.search(r"[?&]id=([A-Za-z0-9_-]+)", url)
    if m:
        return m.group(1)
    if re.fullmatch(r"[A-Za-z0-9_-]{15,}", url):
        return url
    raise ValueError("Could not find a folder ID in that link.")


def list_drive_files(folder_id: str, key: str, jobs: list, used: set, depth: int = 0) -> None:
    """Recursively collect download jobs: (url, params, target_name)."""
    page_token = None
    while True:
        params = {
            "q": f"'{folder_id}' in parents and trashed = false",
            "key": key,
            "fields": "nextPageToken, files(id, name, mimeType)",
            "pageSize": 1000,
            "supportsAllDrives": "true",
            "includeItemsFromAllDrives": "true",
        }
        if page_token:
            params["pageToken"] = page_token
        data = api_get_json(params)

        for f in data.get("files", []):
            name, mime, fid = f["name"], f["mimeType"], f["id"]
            if mime == FOLDER_MIME:
                if depth < 5:
                    list_drive_files(fid, key, jobs, used, depth + 1)
                continue
            if mime.startswith("application/vnd.google-apps."):
                url = f"{DRIVE_API}/{fid}/export"
                req_params = {"mimeType": "application/pdf", "key": key}
                if not name.lower().endswith(".pdf"):
                    name += ".pdf"
            else:
                url = f"{DRIVE_API}/{fid}"
                req_params = {"alt": "media", "key": key, "supportsAllDrives": "true"}

            if Path(name).suffix.lower() not in SUPPORTED_EXT:
                continue
            base = Path(name).name
            stem, suffix, n = Path(base).stem, Path(base).suffix, 1
            while base.lower() in used:
                base = f"{stem}_{n}{suffix}"
                n += 1
            used.add(base.lower())
            jobs.append((url, req_params, base))

        page_token = data.get("nextPageToken")
        if not page_token:
            break


def _download_one(job, dest: str):
    """Download one file with retries, then compress if > 1 MB. Returns (ok, name, error)."""
    url, params, name = job
    target = Path(dest) / name
    part = target.with_name(name + ".part")
    err = None
    for attempt in range(MAX_ATTEMPTS):
        try:
            sess = get_session(fresh=attempt > 0)
            with sess.get(url, params=params, stream=True, timeout=(15, 120)) as resp:
                if resp.status_code != 200:
                    err = f"HTTP {resp.status_code}"
                    if resp.status_code in (401, 403, 404):
                        break  # permission/not-found: retrying won't help
                    time.sleep(1.5 * (attempt + 1))
                    continue
                with open(part, "wb") as out:
                    for chunk in resp.iter_content(1024 * 256):
                        if chunk:
                            out.write(chunk)
            os.replace(part, target)
            compress_file(target)
            return True, name, None
        except Exception as e:
            err = f"{type(e).__name__}"
            time.sleep(1.5 * (attempt + 1))
    part.unlink(missing_ok=True)
    return False, name, err


def download_drive_folder(folder_id: str, dest: str, key: str, progress=None):
    """Returns (downloaded_count, failed_list)."""
    jobs: list = []
    list_drive_files(folder_id, key, jobs, set())
    total, done, ok, failed = len(jobs), 0, 0, []
    with ThreadPoolExecutor(max_workers=dl_workers) as ex:
        futures = [ex.submit(_download_one, j, dest) for j in jobs]
        for fut in as_completed(futures):
            success, name, err = fut.result()
            if success:
                ok += 1
            else:
                failed.append(f"{name} ({err})")
            done += 1
            if progress:
                progress(done, total)
    return ok, failed


# ------------------------------------------------------------------------- UI
source = st.radio("Source", ["Upload files", "Google Drive link"], horizontal=True)
uploads, drive_url = None, ""
if source == "Upload files":
    uploads = st.file_uploader("Select all files from your folder (Ctrl+A in the dialog)",
                               type=[e.strip(".") for e in P.SUPPORTED], accept_multiple_files=True)
else:
    drive_url = st.text_input("Drive folder link (must be shared as 'Anyone with the link')")

if st.button("Extract", type="primary"):
    work = tempfile.mkdtemp()
    try:
        if source == "Upload files":
            if not uploads:
                st.error("Please select at least one file."); st.stop()
            for u in uploads:
                (Path(work) / Path(u.name).name).write_bytes(u.getvalue())
            with st.spinner("Compressing large files..."):
                b, a = compress_dir(work)
            if b > a:
                st.info(f"Compressed files: {b/1e6:.1f} MB -> {a/1e6:.1f} MB")
        else:
            if not drive_url.strip():
                st.error("Please paste a Google Drive folder link."); st.stop()
            try:
                if drive_key:
                    folder_id = extract_folder_id(drive_url)
                    dbar = st.progress(0.0, text="Listing Drive folder...")
                    n_dl, failed_dl = download_drive_folder(
                        folder_id, work, drive_key,
                        progress=lambda i, n: dbar.progress(i / max(n, 1), text=f"Downloaded {i}/{n} files"))
                    dbar.empty()
                    if failed_dl:
                        st.warning(f"{len(failed_dl)} file(s) could not be downloaded after {MAX_ATTEMPTS} "
                                   "attempts: " + ", ".join(failed_dl[:10]) + (" ..." if len(failed_dl) > 10 else ""))
                    if n_dl == 0:
                        st.error("No files were downloaded. Check that the folder is shared as "
                                 "'Anyone with the link' and has PDF/PNG/JPG/WEBP files.")
                        st.stop()
                    b = sum(p.stat().st_size for p in Path(work).iterdir() if p.is_file())
                    st.caption(f"Downloaded {n_dl} files ({b/1e6:.1f} MB after compression)")
                else:
                    import gdown
                    with st.spinner("Downloading from Drive (gdown fallback)..."):
                        try:
                            gdown.download_folder(drive_url, output=work, quiet=True, remaining_ok=True)
                        except TypeError:
                            gdown.download_folder(drive_url, output=work, quiet=True)
                    with st.spinner("Compressing large files..."):
                        compress_dir(work)
            except ValueError as e:
                st.error(str(e)); st.stop()
            except RuntimeError as e:
                st.error(f"{e}\n\nMake sure the Google Drive API is enabled for your API key's project "
                         "and the folder is shared as 'Anyone with the link'.")
                st.stop()
        files, skipped = P.collect_files(work)
        if not files:
            st.error("No supported files (PDF, PNG, JPG, WEBP) found."); st.stop()
        if skipped:
            st.warning(f"{len(skipped)} file(s) skipped (see 'Data Not Available' sheet in the output).")
        bar = st.progress(0.0, text="Starting...")
        result, docs = P.process(
            files, api_key, model, fields, workers,
            progress=lambda i, n, name: bar.progress(i / n, text=f"{i}/{n} done: {name}"))
        st.session_state["xlsx"] = P.export_xlsx(result, docs, fields, skipped)
        st.session_state["stats"] = (len(docs), sum(d["status"] != "OK" for d in docs),
                                     sum(bool(r["flag"]) for r in result["resolved"]))
    finally:
        shutil.rmtree(work, ignore_errors=True)

if "xlsx" in st.session_state:
    n, failed, flags = st.session_state["stats"]
    st.success(f"{n} documents processed | {failed} failed | {flags} fields flagged for review")
    st.download_button("Download Excel", st.session_state["xlsx"], file_name="extracted_data.xlsx",
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")