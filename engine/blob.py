"""
engine/blob.py
──────────────
Azure Blob Storage helper.

Two responsibilities
--------------------
1. DOWNLOAD — pulls monthly combined RADET files from Azure on demand.
   Container : combine-radets-xls  (AZURE_CONTAINER_NAME)
   Blob path : {YYYY-MM-DD}/ACE-1_Combined_RADET-{YYYY-MM-DD}.xlsx

2. UPLOAD   — pushes finished retention workbooks back to Azure.
   Container : art-cohort-retention-analysis  (OUTPUT_CONTAINER)
   Blob path : {YYYY-MM-DD}/{filename}.xlsx

Environment variables (loaded from .env by main.py)
----------------------------------------------------
    AZURE_STORAGE_CONN_STR   — full Azure Storage connection string
    AZURE_CONTAINER_NAME     — RADET source container  (default: combine-radets-xls)
"""

import calendar
import os
from datetime import date
from pathlib import Path

# Container that receives finished retention workbooks
_OUTPUT_CONTAINER = "art-cohort-retention-analysis"


def _end_of_month(d: date) -> date:
    """Return the last day of the month for a given date."""
    last_day = calendar.monthrange(d.year, d.month)[1]
    return date(d.year, d.month, last_day)


def _blob_prefix(month: date) -> str:
    """
    Return the blob name prefix to search for.

    Blob structure in Azure:
        {YYYY-MM-DD}/ACE-1_Combined_RADET-{YYYY-MM-DD}.xlsx

    We always target the end-of-month snapshot, so:
        date(2025, 10, 1) -> '2025-10-31/ACE-1_Combined_RADET-2025-10-31'
    """
    eom = _end_of_month(month)
    ds  = eom.strftime('%Y-%m-%d')
    return f"{ds}/ACE-1_Combined_RADET-{ds}"


def ensure_radet(folder: Path, month: date) -> bool:
    """
    Ensure the local folder contains a RADET .xlsx file for the given month.

    Steps
    -----
    1. If the folder already has a .xlsx file → return True immediately (cache hit).
    2. Otherwise, connect to Azure Blob Storage and search for a blob whose name
       starts with  ACE-1_Combined_RADET-{YYYY}-{MM}-{last_day}
    3. Download the first matching blob into `folder`.
    4. Return True if a file is now available, False if not found or on error.

    Parameters
    ----------
    folder : local monthly folder, e.g. Path('data/oct2023')
    month  : first day of the target month, e.g. date(2023, 10, 1)

    Returns
    -------
    True  — file is available locally (was already there or just downloaded)
    False — no file found (Azure not configured, blob not found, or error)
    """
    # ── 1. Cache-first check ──────────────────────────────────────────────────
    existing = [f for f in folder.glob("*.xlsx") if not f.name.startswith("~$")]
    if existing:
        return True   # already have it — skip Azure entirely

    # ── 2. Check Azure credentials ────────────────────────────────────────────
    conn_str  = os.environ.get("AZURE_STORAGE_CONN_STR", "").strip()
    container = os.environ.get("AZURE_CONTAINER_NAME", "combine-radets-xls").strip()

    if not conn_str or "AccountKey=xxxx" in conn_str:
        # Credentials not configured — local-only mode
        return False

    # ── 3. Search blob container ──────────────────────────────────────────────
    try:
        from azure.storage.blob import BlobServiceClient
    except ImportError:
        print("      [Azure] azure-storage-blob not installed — run: pip install azure-storage-blob")
        return False

    prefix = _blob_prefix(month)

    try:
        service  = BlobServiceClient.from_connection_string(conn_str)
        ctr      = service.get_container_client(container)
        matches  = list(ctr.list_blobs(name_starts_with=prefix))

        if not matches:
            return False

        # Pick the first (and usually only) match
        blob_name = matches[0].name
        folder.mkdir(parents=True, exist_ok=True)
        dest = folder / Path(blob_name).name   # keep original filename

        max_retries = 3
        for attempt in range(1, max_retries + 1):
            try:
                print(f"      [Azure] Downloading  {blob_name}  (attempt {attempt}/{max_retries})")
                print(f"              -> {folder}/")

                with open(dest, "wb") as fh:
                    stream = ctr.download_blob(blob_name)
                    fh.write(stream.readall())

                # Verify integrity
                import zipfile
                with zipfile.ZipFile(dest) as z:
                    bad = z.testzip()
                    if bad:
                        raise zipfile.BadZipFile(f"Bad file in zip: {bad}")

                print(f"      [Azure] Done ({dest.stat().st_size / 1_048_576:.1f} MB)")
                return True

            except Exception as exc:
                print(f"      [Azure] Attempt {attempt} failed: {exc}")
                if dest.exists():
                    dest.unlink()
                if attempt == max_retries:
                    print(f"      [Azure] All {max_retries} attempts failed — skipping {blob_name}")
                    return False

    except Exception as exc:
        print(f"      [Azure] Error for {prefix}*: {exc}")
        return False


def upload_output(local_path: Path) -> bool:
    """
    Upload a finished retention workbook to Azure Blob Storage.

    Blob path  :  {YYYY-MM-DD}/{filename}
    Container  :  art-cohort-retention-analysis

    Parameters
    ----------
    local_path : path to the local .xlsx file to upload

    Returns
    -------
    True  — file uploaded successfully
    False — Azure not configured, or upload failed
    """
    # ── 1. Check Azure credentials ────────────────────────────────────────────
    conn_str = os.environ.get("AZURE_STORAGE_CONN_STR", "").strip()

    if not conn_str or "AccountKey=xxxx" in conn_str:
        return False   # local-only mode — skip silently

    # ── 2. Import SDK ─────────────────────────────────────────────────────────
    try:
        from azure.storage.blob import BlobServiceClient
    except ImportError:
        print("      [Azure] azure-storage-blob not installed — run: pip install azure-storage-blob")
        return False

    # ── 3. Blob name = filename only — always overwrites the same blob ────────
    blob_name = local_path.name   # e.g. "All_Cohorts_retention.xlsx"

    # ── 4. Upload with chunked transfer and retry ─────────────────────────────
    max_retries  = 3
    chunk_size   = 4 * 1024 * 1024   # 4 MB chunks
    size_mb      = local_path.stat().st_size / 1_048_576

    for attempt in range(1, max_retries + 1):
        try:
            service = BlobServiceClient.from_connection_string(
                conn_str,
                max_single_put_size  = chunk_size,
                max_block_size       = chunk_size,
            )
            ctr = service.get_container_client(_OUTPUT_CONTAINER)

            print(f"      [Azure] Uploading  {blob_name}  ({size_mb:.1f} MB)  attempt {attempt}/{max_retries}")
            print(f"              -> container: {_OUTPUT_CONTAINER}")

            with open(local_path, "rb") as fh:
                ctr.upload_blob(
                    blob_name, fh,
                    overwrite          = True,
                    max_concurrency    = 4,
                )

            print(f"      [Azure] Upload done ✓")
            return True

        except Exception as exc:
            print(f"      [Azure] Upload attempt {attempt} failed: {exc}")
            if attempt == max_retries:
                print(f"      [Azure] All {max_retries} upload attempts failed.")
                return False
