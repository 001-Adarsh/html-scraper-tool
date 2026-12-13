"""
Image URL Classification & Processing for Product Details Report Tool (Columns B, C, D, E).

Rules:
1. Perform an actual HTTP response-header check for `Access-Control-Allow-Origin`
   (with `Origin: https://seller.indiamart.com`).
2. Check whether the URL belongs to `imimg.com` (or any subdomain of `imimg.com`).
3. Classification:
   - Condition 1 ("CORS-restricted or imimg.com URL"):
       Missing/disallowed `Access-Control-Allow-Origin` OR `imimg.com` domain.
       -> Convert via ImageKit (URL to Non-CORS Policy URL Converter), NO resizing.
   - Condition 2 ("Direct resizable URL"):
       Has valid `Access-Control-Allow-Origin` AND NOT `imimg.com`.
       -> Resize directly via Bulk Image Resizer (Pillow) without ImageKit:
          * Auto-Resize enabled
          * If either dimension < 1000 px -> place on 1000 x 1000 px canvas (aspect ratio preserved)
          * If both dimensions >= 1000 px (including > 1000 px) -> preserve aspect ratio & dimensions
          * Output quality: 100%
4. Replace original URL in Columns B, C, D, E only after successful processing.
"""

import base64
import datetime
import gc
import hashlib
import io
import json
import os
import random
import string
import threading
import time
import urllib.parse
from concurrent.futures import ThreadPoolExecutor, as_completed

import requests
from requests.adapters import HTTPAdapter
from PIL import Image, ImageFile, ImageOps

ImageFile.LOAD_TRUNCATED_IMAGES = True

_HTTP_SESSION = requests.Session()
_ADAPTER = HTTPAdapter(pool_connections=32, pool_maxsize=32)
_HTTP_SESSION.mount("http://", _ADAPTER)
_HTTP_SESSION.mount("https://", _ADAPTER)

_IMAGEKIT_SEMAPHORE = threading.Semaphore(6)
_URL_RESULT_CACHE = {}

CURRENT_DIR = os.path.dirname(os.path.abspath(__file__))
UNBLUR_APP_DIR = os.path.join(CURRENT_DIR, "unblur-app")
RESIZED_DIR = os.path.join(CURRENT_DIR, "static", "resized")
os.makedirs(RESIZED_DIR, exist_ok=True)

IMAGE_URL_COLUMNS = (
    "Product Image1 Url",
    "Product Image2 Url",
    "Product Image3 Url",
    "Product Image4 Url",
)

INDIAMART_ORIGIN = "https://seller.indiamart.com"
REQUEST_HEADERS = {
    "Origin": INDIAMART_ORIGIN,
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/131.0.0.0 Safari/537.36"
    ),
    "Accept": "image/avif,image/webp,image/apng,image/*,*/*;q=0.8",
}


def is_imimg_domain(url: str) -> bool:
    """Return True if the URL belongs to imimg.com or any subdomain of imimg.com."""
    try:
        host = (urllib.parse.urlparse(url).hostname or "").strip().lower()
        return host == "imimg.com" or host.endswith(".imimg.com")
    except Exception:
        return False


def has_valid_cors_header(acao_value: str) -> bool:
    """Return True if Access-Control-Allow-Origin allows seller.indiamart.com."""
    if not acao_value:
        return False
    val = acao_value.strip()
    if val == "*":
        return True
    origins = [part.strip().lower() for part in val.split(",") if part.strip()]
    return INDIAMART_ORIGIN.lower() in origins


def _load_imagekit_accounts():
    """Load enabled ImageKit accounts from environment variables or config file."""
    prefix = os.environ.get("IMAGEKIT_FOLDER_PREFIX", "/expiring_15d")
    env_pk = (os.environ.get("IMAGEKIT_PRIVATE_KEY") or "").strip()
    if env_pk:
        return [{"name": "EnvPrimary", "private_key": env_pk}], prefix

    candidates = [
        os.path.join(CURRENT_DIR, "imagekit_config.local.json"),
        os.path.join(UNBLUR_APP_DIR, "imagekit_config.local.json"),
        os.path.join(CURRENT_DIR, "imagekit_config.json"),
        os.path.join(UNBLUR_APP_DIR, "imagekit_config.json"),
    ]
    cfg_path = next((p for p in candidates if os.path.exists(p)), None)
    if not cfg_path:
        return [], prefix
    with open(cfg_path, "r", encoding="utf-8") as f:
        cfg = json.load(f)
    prefix = cfg.get("folder_prefix", prefix)
    accounts = [a for a in cfg.get("accounts", []) if a.get("enabled", True) and a.get("private_key")]
    if not accounts and cfg.get("private_key"):
        accounts = [{"name": "Primary", "private_key": cfg["private_key"]}]
    return accounts, prefix


def _upload_to_imagekit(img_bytes: bytes, filename: str, source_url: str = None) -> str:
    """Upload image to ImageKit without resizing (Condition 1). Tries URL upload first, then base64 fallback."""
    accounts, prefix = _load_imagekit_accounts()
    if not accounts:
        raise RuntimeError("ImageKit private key is not configured.")

    today_str = datetime.datetime.now().strftime("%Y-%m-%d")
    rand_tag = "".join(random.choices(string.ascii_uppercase + string.digits, k=6))
    target_folder = f"{prefix.rstrip('/')}/{today_str}/pdr_{rand_tag}"

    candidates = []
    if source_url:
        candidates.append(source_url)
    candidates.append(base64.b64encode(img_bytes).decode("ascii"))

    last_err = "ImageKit upload failed"
    for acc in accounts:
        pk = acc.get("private_key", "").strip()
        if not pk:
            continue
        for file_val in candidates:
            payload = {
                "file": file_val,
                "fileName": filename,
                "folder": target_folder,
                "useUniqueFileName": "false",
                "isPrivateFile": "false",
                "tags": "auto_delete_15d,product_details_report",
            }
            for attempt in range(3):
                try:
                    with _IMAGEKIT_SEMAPHORE:
                        resp = _HTTP_SESSION.post(
                            "https://upload.imagekit.io/api/v1/files/upload",
                            auth=(pk, ""),
                            data=payload,
                            timeout=45,
                        )
                    if resp.status_code == 200:
                        data = resp.json()
                        if data.get("url"):
                            return data["url"]
                        last_err = "ImageKit returned 200 without url"
                        break
                    last_err = f"ImageKit HTTP {resp.status_code}: {resp.text[:200]}"
                    if resp.status_code in (429, 500, 502, 503, 504) and attempt < 2:
                        time.sleep(1.0 * (attempt + 1))
                        continue
                    break
                except (requests.exceptions.Timeout, requests.exceptions.ConnectionError) as exc:
                    last_err = str(exc)
                    if attempt < 2:
                        time.sleep(1.0 * (attempt + 1))
                        continue
    raise RuntimeError(last_err)


def _resize_image_bytes(img_bytes: bytes) -> dict:
    """
    Bulk Image Resizer logic:
    - Resize ONLY if BOTH width < 1000 px AND height < 1000 px -> place on 1000 x 1000 px canvas (quality 100%).
    - Otherwise (either width >= 1000 px OR height >= 1000 px) -> do NOT resize; preserve original bytes & dimensions.
    """
    with Image.open(io.BytesIO(img_bytes)) as raw_img:
        img = ImageOps.exif_transpose(raw_img)
        orig_w, orig_h = img.size
        orig_fmt = (raw_img.format or "JPEG").upper()
        save_format = orig_fmt if orig_fmt in ("JPEG", "PNG", "WEBP") else "JPEG"
        has_alpha = img.mode in ("RGBA", "LA") or (img.mode == "P" and "transparency" in img.info)

        needs_canvas = orig_w < 1000 and orig_h < 1000
        if not needs_canvas:
            return {
                "bytes": img_bytes,
                "format": save_format,
                "orig_dimensions": [orig_w, orig_h],
                "new_dimensions": [orig_w, orig_h],
                "resized": False,
                "canvas_padded": False,
                "quality": 100,
            }

        canvas_w, canvas_h = 1000, 1000
        scale = min(canvas_w / orig_w, canvas_h / orig_h)
        scaled_w = max(1, round(orig_w * scale))
        scaled_h = max(1, round(orig_h * scale))

        if has_alpha and save_format in ("PNG", "WEBP"):
            work_img = img.convert("RGBA")
            resized_fg = work_img.resize((scaled_w, scaled_h), Image.Resampling.LANCZOS)
            out_img = Image.new("RGBA", (canvas_w, canvas_h), (255, 255, 255, 0))
            offset = ((canvas_w - scaled_w) // 2, (canvas_h - scaled_h) // 2)
            out_img.paste(resized_fg, offset, resized_fg)
        else:
            if has_alpha:
                rgba = img.convert("RGBA")
                white_bg = Image.new("RGB", rgba.size, (255, 255, 255))
                white_bg.paste(rgba, mask=rgba.split()[3])
                work_img = white_bg
            elif img.mode != "RGB":
                work_img = img.convert("RGB")
            else:
                work_img = img
            resized_fg = work_img.resize((scaled_w, scaled_h), Image.Resampling.LANCZOS)
            out_img = Image.new("RGB", (canvas_w, canvas_h), (255, 255, 255))
            offset = ((canvas_w - scaled_w) // 2, (canvas_h - scaled_h) // 2)
            out_img.paste(resized_fg, offset)

        out_buf = io.BytesIO()
        save_kwargs = {"format": save_format, "optimize": True}
        if save_format in ("JPEG", "WEBP"):
            save_kwargs["quality"] = 100
            if save_format == "JPEG":
                save_kwargs["subsampling"] = 0
        out_img.save(out_buf, **save_kwargs)
        out_bytes = out_buf.getvalue()

    return {
        "bytes": out_bytes,
        "format": save_format,
        "orig_dimensions": [orig_w, orig_h],
        "new_dimensions": [canvas_w, canvas_h],
        "resized": True,
        "canvas_padded": True,
        "quality": 100,
    }


def _save_resized_local(res: dict, orig_url: str, base_url: str) -> str:
    save_format = res["format"]
    ext = "jpg" if save_format == "JPEG" else save_format.lower()
    url_hash = hashlib.sha1(orig_url.encode("utf-8")).hexdigest()[:16]
    filename = f"resized_{url_hash}.{ext}"
    out_path = os.path.join(RESIZED_DIR, filename)
    with open(out_path, "wb") as f:
        f.write(res["bytes"])
    clean_base = (base_url or "http://localhost:8080").rstrip("/")
    return f"{clean_base}/resized/{filename}"


def _safe_filename_from_url(url: str, img_format: str) -> str:
    path = urllib.parse.urlparse(url).path
    base = os.path.basename(path) or "image"
    base = "".join(c if c.isalnum() or c in "._-" else "_" for c in base)[:60]
    ext = "jpg" if img_format == "JPEG" else img_format.lower()
    if not base.lower().endswith((".jpg", ".jpeg", ".png", ".webp")):
        base = f"{base}.{ext}"
    return base


def process_single_image_url(url: str, base_url: str = "http://localhost:8080") -> dict:
    """
    Inspect, classify, and process a single image URL.
    Returns metadata including `success`, `classification`, `processed_url`, and `error`.
    """
    clean_url = (url or "").strip()
    if not clean_url or not clean_url.lower().startswith(("http://", "https://")):
        return {
            "original_url": url,
            "processed_url": url,
            "success": False,
            "classification": "invalid",
            "error": "Invalid or non-HTTP URL",
        }

    cache_key = (clean_url, (base_url or "http://localhost:8080").rstrip("/"))
    if cache_key in _URL_RESULT_CACHE:
        return dict(_URL_RESULT_CACHE[cache_key])

    is_imimg = is_imimg_domain(clean_url)

    try:
        resp = _HTTP_SESSION.get(clean_url, headers=REQUEST_HEADERS, timeout=15, allow_redirects=True)
        if resp.status_code != 200:
            return {
                "original_url": clean_url,
                "processed_url": clean_url,
                "success": False,
                "classification": "error",
                "error": f"HTTP {resp.status_code}",
            }

        img_bytes = resp.content
        if not img_bytes:
            return {
                "original_url": clean_url,
                "processed_url": clean_url,
                "success": False,
                "classification": "error",
                "error": "Empty response body",
            }

        # Verify valid image
        with Image.open(io.BytesIO(img_bytes)) as probe:
            orig_w, orig_h = probe.size
            img_fmt = (probe.format or "JPEG").upper()

        acao = resp.headers.get("Access-Control-Allow-Origin", "")
        cors_ok = has_valid_cors_header(acao)

        # Resize ONLY if BOTH width < 1000 and height < 1000; otherwise keep original dimensions
        res = _resize_image_bytes(img_bytes)

        if is_imimg or not cors_ok:
            accounts, _ = _load_imagekit_accounts()
            ik_err = ""
            if accounts:
                # Condition 1: CORS-restricted or imimg.com -> ImageKit (with /resized/ fallback if auth fails)
                try:
                    fname = _safe_filename_from_url(clean_url, res["format"])
                    ik_url = _upload_to_imagekit(
                        res["bytes"],
                        fname,
                        source_url=None if res["resized"] else clean_url,
                    )
                    processed_url = ik_url
                    tool_used = "bulk_image_resizer+url_to_non_cors_converter" if res["resized"] else "url_to_non_cors_converter"
                except Exception as exc:
                    ik_err = str(exc)
                    processed_url = _save_resized_local(res, clean_url, base_url)
                    tool_used = "bulk_image_resizer+cors_proxy_ik_fallback" if res["resized"] else "cors_proxy_ik_fallback"
            else:
                # Fallback when ImageKit key is not configured: serve resized/non-CORS image from /resized/
                processed_url = _save_resized_local(res, clean_url, base_url)
                tool_used = "bulk_image_resizer+cors_proxy" if res["resized"] else "cors_proxy_local_fallback"
            result = {
                "original_url": clean_url,
                "processed_url": processed_url,
                "success": True,
                "classification": "cors_restricted_or_imimg",
                "tool_used": tool_used,
                "has_cors_header": cors_ok,
                "is_imimg": is_imimg,
                "resized": res["resized"],
                "canvas_padded": res["canvas_padded"],
                "orig_dimensions": res["orig_dimensions"],
                "new_dimensions": res["new_dimensions"],
                "quality": res["quality"],
                "imagekit_error": ik_err,
            }
            if len(_URL_RESULT_CACHE) > 500:
                _URL_RESULT_CACHE.clear()
            _URL_RESULT_CACHE[cache_key] = result
            return result

        # Condition 2: Direct resizable URL (CORS-OK and non-imimg.com)
        local_url = _save_resized_local(res, clean_url, base_url) if res["resized"] else clean_url
        result = {
            "original_url": clean_url,
            "processed_url": local_url,
            "success": True,
            "classification": "direct_resizable",
            "tool_used": "bulk_image_resizer" if res["resized"] else "direct_original",
            "has_cors_header": True,
            "is_imimg": False,
            "resized": res["resized"],
            "canvas_padded": res["canvas_padded"],
            "orig_dimensions": res["orig_dimensions"],
            "new_dimensions": res["new_dimensions"],
            "quality": res["quality"],
        }
        _URL_RESULT_CACHE[cache_key] = result
        return result
    except Exception as exc:
        return {
            "original_url": clean_url,
            "processed_url": clean_url,
            "success": False,
            "classification": "error",
            "error": str(exc),
        }


def process_product_image_urls(products: list, base_url: str = "http://localhost:8080", progress_cb=None) -> tuple:
    """
    Process all source image URLs in Columns B, C, D, E across `products`.
    Returns (updated_products, image_processing_summary).
    """
    updated = [dict(p) for p in (products or [])]
    unique_urls = []
    seen = set()

    for p in updated:
        for col in IMAGE_URL_COLUMNS:
            val = (p.get(col) or "").strip()
            if val and val not in seen:
                seen.add(val)
                unique_urls.append(val)

    results_by_url = {}
    if unique_urls:
        max_w = max(1, int(os.environ.get("IMAGE_WORKERS", 2)))
        workers = min(max_w, len(unique_urls))
        done_count = 0
        with ThreadPoolExecutor(max_workers=workers) as pool:
            future_map = {pool.submit(process_single_image_url, u, base_url): u for u in unique_urls}
            for fut in as_completed(future_map):
                orig_u = future_map[fut]
                try:
                    results_by_url[orig_u] = fut.result()
                except Exception as exc:
                    results_by_url[orig_u] = {
                        "original_url": orig_u,
                        "processed_url": orig_u,
                        "success": False,
                        "classification": "error",
                        "error": str(exc),
                    }
                done_count += 1
                if progress_cb and (done_count % 10 == 0 or done_count == len(unique_urls)):
                    try:
                        progress_cb(done_count, len(unique_urls))
                    except Exception:
                        pass
                if done_count % 25 == 0:
                    gc.collect()
        gc.collect()

    # Replace URLs in Columns B, C, D, E only after successful processing
    for p in updated:
        for col in IMAGE_URL_COLUMNS:
            val = (p.get(col) or "").strip()
            if not val:
                continue
            info = results_by_url.get(val)
            if info and info.get("success") and info.get("processed_url"):
                p[col] = info["processed_url"]

    details = [results_by_url[u] for u in unique_urls]
    ik_errors = []
    for d in details:
        err_str = d.get("imagekit_error") or ""
        if err_str and err_str not in ik_errors:
            ik_errors.append(err_str)
    summary = {
        "total_unique_urls": len(unique_urls),
        "cors_or_imimg_converted": sum(1 for d in details if d.get("success") and d.get("classification") == "cors_restricted_or_imimg"),
        "direct_resized": sum(1 for d in details if d.get("success") and d.get("classification") == "direct_resizable"),
        "failed_urls": sum(1 for d in details if not d.get("success")),
        "imagekit_errors": ik_errors,
        "details": details,
    }
    return updated, summary


def clear_resized_dir() -> dict:
    """Delete all cached/resized image files from RESIZED_DIR and clear URL result cache."""
    deleted = 0
    errors = 0
    if os.path.exists(RESIZED_DIR):
        for fname in os.listdir(RESIZED_DIR):
            if fname == ".gitkeep":
                continue
            fpath = os.path.join(RESIZED_DIR, fname)
            if os.path.isfile(fpath):
                try:
                    os.remove(fpath)
                    deleted += 1
                except Exception:
                    errors += 1
    _URL_RESULT_CACHE.clear()
    return {"status": "success", "deleted_files": deleted, "errors": errors, "resized_dir": RESIZED_DIR}


def run_imagekit_15d_cleanup(retention_days: int = 15) -> dict:
    """Delete /expiring_15d/YYYY-MM-DD folders older than retention_days via ImageKit Delete Folder API."""
    accounts, prefix = _load_imagekit_accounts()
    if not accounts:
        return {"status": "skipped", "reason": "No ImageKit private key configured", "deleted_folders": []}

    clean_prefix = "/" + prefix.strip("/")
    cutoff_date = datetime.date.today() - datetime.timedelta(days=retention_days)
    deleted_folders = []
    checked_folders = 0

    for acc in accounts:
        pk = (acc.get("private_key") or "").strip()
        if not pk:
            continue
        try:
            list_resp = _HTTP_SESSION.get(
                "https://api.imagekit.io/v1/files",
                auth=(pk, ""),
                params={"type": "folder", "path": clean_prefix, "limit": 100},
                timeout=20,
            )
            if list_resp.status_code != 200:
                continue
            items = list_resp.json() or []
            for item in items:
                if not isinstance(item, dict) or item.get("type") != "folder":
                    continue
                fname = (item.get("name") or "").strip()
                fpath = item.get("folderPath") or f"{clean_prefix}/{fname}"
                try:
                    fdate = datetime.date.fromisoformat(fname[:10])
                except ValueError:
                    continue
                checked_folders += 1
                if fdate <= cutoff_date:
                    del_resp = _HTTP_SESSION.delete(
                        "https://api.imagekit.io/v1/folder/",
                        auth=(pk, ""),
                        json={"folderPath": fpath},
                        timeout=20,
                    )
                    if del_resp.status_code in (200, 204, 404):
                        deleted_folders.append(fpath)
        except Exception as exc:
            print(f"[!] ImageKit 15d cleanup warning: {exc}")

    return {
        "status": "success",
        "retention_days": retention_days,
        "checked_folders": checked_folders,
        "deleted_count": len(deleted_folders),
        "deleted_folders": deleted_folders,
        "checked_at": datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
    }


def start_cleanup_schedulers():
    """Start hourly background threads for ImageKit 15-day folder auto-delete and local RESIZED_DIR pruning."""
    def _loop():
        time.sleep(15)
        while True:
            try:
                res = run_imagekit_15d_cleanup(15)
                if res.get("deleted_count"):
                    print(f"[+] ImageKit 15-day auto-delete purged: {res['deleted_folders']}")
            except Exception as e:
                print(f"[!] ImageKit cleanup scheduler error: {e}")

            try:
                cutoff = time.time() - (2 * 3600)
                if os.path.exists(RESIZED_DIR):
                    for fname in os.listdir(RESIZED_DIR):
                        if fname == ".gitkeep":
                            continue
                        fpath = os.path.join(RESIZED_DIR, fname)
                        if os.path.isfile(fpath) and os.path.getmtime(fpath) < cutoff:
                            os.remove(fpath)
            except Exception:
                pass

            time.sleep(3600)

    threading.Thread(target=_loop, daemon=True).start()
