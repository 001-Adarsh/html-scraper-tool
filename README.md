# HTML Scraper Tool

Universal Catalogue Details Extractor & Dynamic Parser Suite with Next.js `__NEXT_DATA__` + `/api/view_more` pagination, DOM clustering fallback, dynamic Excel/CSV ingestion, and 1000x1000 ImageKit/Pillow image processing.

## Local Setup

```bash
pip install -r requirements.txt
python -u local_app.py
```

Open `http://localhost:8080/`.

## Deploy to Render

1. Push this repository to GitHub.
2. In the Render Dashboard, click **New +** -> **Blueprint** (or **Web Service**) and connect this repository.
3. Render reads `render.yaml` automatically (`buildCommand: pip install -r requirements.txt`, `startCommand: python -u local_app.py`).
4. Set environment variable `IMAGEKIT_PRIVATE_KEY` in Render if you want ImageKit CDN uploads enabled for `imimg.com` / CORS-restricted images.
