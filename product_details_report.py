"""
Universal Product Group Audit Report Tool
Extracts complete product details across all product groups for ANY IndiaMART catalogue URL
(supporting both standard indiamart.com seller directories and custom domains like super-welds.com),
conforming strictly to the 10-column Excel format.

Columns:
1. Product Name ( max 100 characters)
2. Product Image1 Url
3. Product Image2 Url
4. Product Image3 Url
5. Product Image4 Url
6. Product Description ( max 4000 characters)
7. Product Price ( max 10 Digits)
8. Product Unit type
9. Product Minimum Order Quantity ( max 10 Digits)
10. Product Group Name
"""

import sys
import os
import re
import html
import json
import time
import urllib3
import requests
from urllib.parse import urljoin, urlparse, quote
from bs4 import BeautifulSoup
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

def deduplicate_export_rows(products):
    """Remove duplicate rows during file generation when Column A (Name), Column B (Image1 Url), and Column C (Image2 Url) match exactly."""
    seen = set()
    filtered = []
    for p in products:
        col_a = str(p.get("Product Name ( max 100 characters)") or "")
        col_b = str(p.get("Product Image1 Url") or "")
        col_c = str(p.get("Product Image2 Url") or "")
        key = (col_a, col_b, col_c)
        if col_a and key in seen:
            continue
        if col_a:
            seen.add(key)
        filtered.append(p)
    return filtered


class UniversalProductGroupAuditor:
    def __init__(self, target_url, output_path=None, process_images=False, progress_cb=None):
        self.target_url = target_url.strip()
        if self.target_url and not self.target_url.startswith(('http://', 'https://')):
            self.target_url = 'https://' + self.target_url
        self.output_path = output_path
        self.process_images = process_images
        self.progress_cb = progress_cb
        self._verify_ssl = True
        self.session = requests.Session()
        self.session.headers.update({
            'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/122.0.0.0 Safari/537.36',
            'Accept-Language': 'en-US,en;q=0.9',
            'Accept': 'text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8'
        })
        self.proxy_pool = self._parse_proxy_pool()
        self._proxy_idx = 0
        if self.proxy_pool:
            p0 = self.proxy_pool[0]
            self.session.proxies.update({"http": p0, "https": p0})
        self.proxy_configured = bool(self.proxy_pool)
        self.company_name = "Catalogue"
        self.groups = {}
        self.products = []
        self.blocked_reason = None
        self.errors = []

    @staticmethod
    def _parse_proxy_pool():
        """Parse PROXY_LIST (comma/newline separated) plus PROXY_URL/HTTPS_PROXY/HTTP_PROXY."""
        raw_entries = []
        plist = (os.environ.get("PROXY_LIST") or "").strip()
        if plist:
            for part in re.split(r"[\r\n,;]+", plist):
                part = part.strip()
                if part:
                    raw_entries.append(part)
        for env_k in ("PROXY_URL", "HTTPS_PROXY", "HTTP_PROXY"):
            val = (os.environ.get(env_k) or "").strip()
            if val:
                raw_entries.append(val)

        pool = []
        for entry in raw_entries:
            if "://" in entry:
                url = entry
            else:
                # Support host:port:user:pass or host:port
                parts = entry.split(":")
                if len(parts) == 4:
                    host, port, user, pwd = parts
                    url = f"http://{user}:{pwd}@{host}:{port}"
                elif len(parts) == 2:
                    host, port = parts
                    url = f"http://{host}:{port}"
                else:
                    continue
            if url not in pool:
                pool.append(url)
        return pool

    def _next_proxy(self):
        if not self.proxy_pool:
            return None
        p = self.proxy_pool[self._proxy_idx % len(self.proxy_pool)]
        self._proxy_idx += 1
        return p

    def _get(self, url, timeout=15):
        if not self.proxy_pool:
            try:
                return self.session.get(url, timeout=timeout, verify=self._verify_ssl)
            except requests.exceptions.SSLError:
                urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)
                self._verify_ssl = False
                return self.session.get(url, timeout=timeout, verify=False)

        attempts = len(self.proxy_pool)
        last_resp = None
        for _ in range(attempts):
            proxy_url = self._next_proxy()
            proxies = {"http": proxy_url, "https": proxy_url}
            try:
                resp = requests.get(
                    url,
                    headers=self.session.headers,
                    proxies=proxies,
                    timeout=timeout,
                    verify=self._verify_ssl,
                )
                last_resp = resp
                if resp.status_code not in (403, 429, 502, 503):
                    return resp
                self.session.cookies.clear()
            except requests.exceptions.SSLError:
                urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)
                self._verify_ssl = False
                try:
                    resp = requests.get(
                        url,
                        headers=self.session.headers,
                        proxies=proxies,
                        timeout=timeout,
                        verify=False,
                    )
                    last_resp = resp
                    if resp.status_code not in (403, 429, 502, 503):
                        return resp
                    self.session.cookies.clear()
                except Exception:
                    continue
            except (requests.exceptions.ProxyError, requests.exceptions.ConnectTimeout, requests.exceptions.ConnectionError):
                continue

        if last_resp is not None:
            return last_resp
        # Final fallback: try direct if all proxy tunnels failed
        return requests.get(url, headers=self.session.headers, timeout=timeout, verify=self._verify_ssl)

    def clean_digits(self, val, max_len=10):
        if not val:
            return ""
        digits = re.sub(r'[^\d]', '', str(val))
        return digits[:max_len]

    def clean_text(self, val, max_len=100):
        if not val:
            return ""
        cleaned = re.sub(r'\s+', ' ', str(val)).strip()
        return cleaned[:max_len]

    def is_valid_image_url(self, url):
        if not url or not isinstance(url, str):
            return False
        url = url.strip()
        if url.startswith('data:') or 'base64' in url:
            return False
        if any(ign in url.lower() for ign in ['youtube.com', 'vi/', 'noprodimage', 'transparent', '1x1', 'sprite', 'logo', 'pdfimage', 'n_image_t', 'template-tdw', 'tiimg.tistatic.com']):
            return False
        if url.lower().split('?')[0].endswith('.svg'):
            return False
        return url.startswith('http')

    @staticmethod
    def _is_blocked_response(resp):
        if resp is None:
            return True, "No response"
        if resp.status_code in (401, 403, 429, 503):
            return True, f"HTTP {resp.status_code}"
        final_url_lower = (resp.url or "").lower()
        head_lower = (resp.text or "")[:2500].lower()
        if (
            "/verify" in final_url_lower
            or "sign in | indiamart" in head_lower
            or "cf-chl" in head_lower
            or "just a moment" in head_lower
            or ("access denied" in head_lower and len(resp.text or "") < 8000)
        ):
            return True, "Verification/anti-bot gate"
        if resp.status_code != 200:
            return True, f"HTTP {resp.status_code}"
        return False, ""

    def discover_groups(self):
        print(f"[*] Discovering product groups for: {self.target_url}")
        parsed_target = urlparse(self.target_url)
        if parsed_target.path and not parsed_target.path.endswith('/'):
            last_seg = parsed_target.path.rsplit('/', 1)[-1]
            if '.' in last_seg:
                base_url = self.target_url.rsplit('/', 1)[0] + '/'
            else:
                base_url = self.target_url + '/'
        else:
            base_url = self.target_url if self.target_url.endswith('/') else self.target_url + '/'

        # If user passed a .html URL, check if it actually contains product cards (single group page)
        # or if it is a catalogue directory page (e.g. loader-electric-rickshaw.html) linking to group pages.
        is_single_group_candidate = (
            self.target_url.endswith('.html')
            and not any(k in self.target_url.lower() for k in ['products', 'solutions', 'profile'])
        )
        if is_single_group_candidate:
            gname = self.target_url.split('/')[-1].replace('.html', '').replace('-', ' ').title()
            try:
                probe_prods = self.parse_group_page(self.target_url, gname)
                if probe_prods:
                    self.groups[self.target_url] = gname
                    print(f"  [+] Target is a single group URL: '{gname}' ({len(probe_prods)} products)")
                    return self.groups
                print(f"  [*] '{self.target_url}' has 0 direct product cards; treating as catalogue directory...")
            except Exception as e:
                print(f"  [!] Single-group probe warning: {e}")

        # Step A: Fetch Target / Homepage (with automatic fallback to /products.html, /our-products.html, /products-and-services.html, and .html)
        soups = []
        candidate_urls = [self.target_url] if self.target_url.lower().endswith((".html", ".htm")) else []
        if base_url not in candidate_urls:
            candidate_urls.append(base_url)
        for suffix in ("products.html", "our-products.html", "products-and-services.html", "all-products.html"):
            cand = urljoin(base_url, suffix)
            if cand not in candidate_urls:
                candidate_urls.append(cand)
        if parsed_target.path.strip("/") and not self.target_url.lower().endswith((".html", ".htm")):
            html_cand = self.target_url.rstrip("/") + ".html"
            if html_cand not in candidate_urls:
                candidate_urls.append(html_cand)

        r_home = None
        last_block_reason = ""
        for cand_url in candidate_urls:
            try:
                resp = self._get(cand_url, timeout=15)
                blocked, reason_tag = self._is_blocked_response(resp)
                if not blocked:
                    r_home = resp
                    if cand_url != base_url:
                        print(f"  [+] Fallback URL succeeded: {cand_url}")
                    break
                last_block_reason = f"{reason_tag} at {resp.url}"
                print(f"  [!] Candidate {cand_url} failed ({reason_tag}), trying next fallback...")
            except Exception as e:
                last_block_reason = str(e)
                print(f"  [!] Candidate {cand_url} exception: {e}")

        if r_home is None:
            proxy_hint = (
                "Outbound proxy is active but was also blocked."
                if self.proxy_configured
                else "Configure HTTPS_PROXY / PROXY_URL in Render Environment for 1-click scraping, or use 'Paste / Upload Page HTML' below."
            )
            self.blocked_reason = (
                f"Target host blocked all directory URLs ({last_block_reason}). {proxy_hint}"
            )
            self.errors.append(self.blocked_reason)
            print(f"  [!] {self.blocked_reason}")
            return self.groups

        try:
            if r_home.status_code == 200:
                soup_home = BeautifulSoup(r_home.text, 'html.parser')
                soups.append(soup_home)
                og_site = soup_home.find('meta', property='og:site_name')
                og_val = og_site.get('content', '').strip() if og_site else ''
                is_domain_like = bool(re.search(r'\.(com|in|co|net|org|io|biz|info)$', og_val, re.I)) or ('.' in og_val and ' ' not in og_val)
                if og_val and len(og_val) > 2 and not is_domain_like:
                    self.company_name = og_val
                elif soup_home.title and soup_home.title.string:
                    t = soup_home.title.string
                    by_m = re.search(r'by\s+([^,|-]+)', t, re.I)
                    if by_m and len(by_m.group(1).strip()) > 2:
                        self.company_name = by_m.group(1).strip()
                    else:
                        parts = [p.strip() for p in re.split(r'[-–—|]', t) if p.strip()]
                        for p in parts:
                            if not any(gen in p.lower() for gen in ['trader', 'wholesaler', 'distributor', 'manufacturer', 'exporter', 'supplier', 'retailer']):
                                if len(p) > 2:
                                    self.company_name = p.split(',')[0].strip()
                                    break

                if not self.company_name or self.company_name == "Catalogue" or len(self.company_name) > 45 or any(gen == self.company_name.lower() for gen in ['trader', 'wholesaler', 'distributor', 'manufacturer', 'exporter', 'supplier', 'catalogue']):
                    home_txt = soup_home.get_text(" ", strip=True)
                    cp_m = re.search(r'Copyright\s*(?:©|&copy;)?\s*(?:\d{4}\s*)?([A-Za-z0-9 &.,_-]{3,45}?)(?:\s+All\s+rights\s+reserved|\s*\|)', home_txt, re.I)
                    if cp_m and len(cp_m.group(1).strip()) > 2:
                        self.company_name = cp_m.group(1).strip()
                    else:
                        slug = base_url.strip('/').split('/')[-1]
                        if slug and not slug.endswith('.html'):
                            if '.' in slug:
                                slug = re.sub(r'^www\.', '', slug, flags=re.I).split('.')[0]
                            self.company_name = slug.replace('-', ' ').title()

                # Check for window.__COMPANY_DATA__ (IndiaMART standard directory theme)
                match = re.search(r'window\.__COMPANY_DATA__\s*=\s*(\{.*?\});', r_home.text, re.DOTALL)
                if match:
                    try:
                        cdata = json.loads(match.group(1))
                        categories = cdata.get('categories', [])
                        for cat in categories:
                            name = cat.get('name')
                            slug = re.sub(r'[^\w\s-]', '', name.lower()).strip()
                            slug = re.sub(r'[\s_-]+', '-', slug)
                            group_url = f"{base_url}{slug}.html"
                            self.groups[group_url] = name
                        print(f"  [+] Discovered {len(self.groups)} product groups via __COMPANY_DATA__.")
                        return self.groups
                    except Exception:
                        pass
        except Exception as e:
            err_msg = f"Failed to fetch {base_url}: {e}"
            self.errors.append(err_msg)
            print(f"  [!] Home fetch warning: {e}")

        # Step B: Check "Our Products" / "Catalogue" main link (IndiaMART custom domain theme like super-welds.com)
        catalog_url = None
        if soups:
            for a in soups[0].find_all('a', href=True):
                h = a['href']
                txt = a.get_text(strip=True).lower()
                if any(k in txt for k in ['our product', 'product range', 'products', 'all products', 'solutions']):
                    catalog_url = urljoin(base_url, h)
                    break

        if catalog_url and catalog_url != base_url:
            print(f"  [*] Inspecting main catalogue directory: {catalog_url}")
            try:
                r_cat = self._get(catalog_url, timeout=15)
                if r_cat.status_code == 200:
                    soups.append(BeautifulSoup(r_cat.text, 'html.parser'))
            except Exception:
                pass

        # Step C: Traversal across discovered pages
        ignored = ['profile', 'testimonial', 'registration', 'enquiry', 'franchisee', 'terms', 'photos', 'videos', 'sitemap', 'privacy', 'about', 'contact', 'career', 'job', 'news', 'award', 'membership', 'director', '/menu', '/index', '/login', 'blog', 'company-profile']
        for soup in soups:
            for a in soup.find_all('a', href=True):
                href = a['href']
                full = urljoin(base_url, href).split('#')[0]
                txt = a.get_text(strip=True)
                if full.endswith('.html') and not re.search(r'-\d{5,}\.html$', full) and not any(ign in full.lower() for ign in ignored):
                    if catalog_url and full == catalog_url.split('#')[0]:
                        continue
                    clean_name = re.sub(r'\(\d+\)', '', txt).strip()
                    if full not in self.groups and clean_name and len(clean_name) > 2 and 'view' not in clean_name.lower() and clean_name.lower() not in ignored:
                        self.groups[full] = clean_name

        # Non-.html category/group links (e.g. /details/<slug>, /product-category/<slug>, /collection/<slug>)
        group_path_markers = ['/details/', 'details/', '/product-category/', '/category/', '/collection/']
        for soup in soups:
            for a in soup.find_all('a', href=True):
                href = a['href']
                full = urljoin(base_url, href).split('#')[0]
                if any(ign in full.lower() for ign in ignored):
                    continue
                if catalog_url and full.rstrip('/') == catalog_url.split('#')[0].rstrip('/'):
                    continue
                if any(m in href.lower() or m in full.lower() for m in group_path_markers):
                    txt = a.get_text(' ', strip=True)
                    if not txt or any(k in txt.lower() for k in ['view more', 'read more', 'explore', 'products']):
                        card = a.parent.parent if (a.parent and a.parent.parent) else a.parent
                        if card:
                            txt = card.get_text(' ', strip=True)
                            txt = re.sub(r'\b(view\s*more|read\s*more)\b', '', txt, flags=re.I).strip()
                    clean_name = re.sub(r'\(\d+\)', '', txt).strip()
                    if full not in self.groups and clean_name and 2 < len(clean_name) <= 100 and clean_name.lower() not in ignored:
                        self.groups[full] = clean_name

        print(f"  [+] Total product groups discovered: {len(self.groups)}")
        return self.groups

    def parse_group_page(self, gurl, fallback_gname):
        soup = None
        for attempt in range(3):
            try:
                r = self._get(gurl, timeout=15)
                if r.status_code == 429:
                    wait_s = 3 * (attempt + 1)
                    print(f"  [!] Rate limited (429) on {gurl}, retrying in {wait_s}s...")
                    time.sleep(wait_s)
                    continue
                if r.status_code != 200:
                    err_msg = f"Failed to load group '{fallback_gname}' ({gurl}) — HTTP {r.status_code}"
                    self.errors.append(err_msg)
                    print(f"  [!] {err_msg}")
                    return []
                soup = BeautifulSoup(r.text, 'html.parser')
                break
            except Exception as e:
                print(f"  [!] Error fetching {gurl}: {e}")
                if attempt == 2:
                    return []
                time.sleep(1.5)
        if soup is None:
            return []

        # Determine actual group heading
        cat_heading = soup.find(class_=lambda c: c and any(k in str(c) for k in ['category-heading', 'cat-heading', 'group-heading', 'tp_hdng']))
        if cat_heading and len(cat_heading.get_text(strip=True)) > 2:
            gname = cat_heading.get_text(strip=True)
        elif fallback_gname and fallback_gname.lower() not in [self.company_name.lower(), 'catalogue']:
            gname = fallback_gname
        else:
            h1 = soup.find('h1')
            h1_txt = h1.get_text(strip=True) if h1 else ""
            if h1_txt and h1_txt.lower() != self.company_name.lower() and len(h1_txt) > 2:
                gname = h1_txt
            else:
                gname = fallback_gname

        # Detect card style
        cards = []
        for article in soup.find_all('article'):
            cl = article.get('class') or []
            if any(k in cl for k in ['udg-category-item', 'prdCardNew', 'prdCard']):
                cards.append(article)
        if not cards:
            for div in soup.find_all('div'):
                cl = div.get('class') or []
                if any(k in cl for k in ['prdCardNew', 'udg-category-item']) and not any('__' in c for c in cl):
                    cards.append(div)
        if not cards:
            cards = soup.find_all(class_=lambda c: c and any(k in str(c).split() for k in ['prdCard', 'cat-item', 'product-item', 'pdp_img_txt', 'productListSec']))
        if not cards:
            cards = soup.select('div.prod-list-view div.prod, div.prod')
        if not cards:
            cards = soup.select('section.pdp_img_txt')

        # Two-column theme (w15 / w16 pairing e.g. stpl3dprinter.com)
        w15_divs = soup.find_all('div', class_=lambda c: c and 'w15' in str(c))
        if not cards and w15_divs:
            prods = []
            for w15 in w15_divs:
                h2 = w15.find('h2')
                if not h2:
                    continue
                name = self.clean_text(h2.get_text(strip=True), 100)
                if not name or len(name) < 2:
                    continue

                candidate_images = []
                for img in w15.find_all('img'):
                    m_val = img.get('data-multiimg') or ''
                    if m_val:
                        for u in m_val.split(','):
                            u = u.strip()
                            if self.is_valid_image_url(u) and u not in candidate_images:
                                candidate_images.append(u)
                    for attr in ['data-bimg', 'dataimg', 'data-src', 'data-original', 'src']:
                        val = img.get(attr)
                        if self.is_valid_image_url(val) and val not in candidate_images:
                            candidate_images.append(val)

                img1 = candidate_images[0] if len(candidate_images) > 0 else ""
                img2 = candidate_images[1] if len(candidate_images) > 1 else ""
                img3 = candidate_images[2] if len(candidate_images) > 2 else ""
                img4 = candidate_images[3] if len(candidate_images) > 3 else ""

                w16 = w15.find_next_sibling('div', class_=lambda c: c and 'w16' in str(c))
                price_val = ""
                unit_val = ""
                moq_val = ""
                desc_parts = []

                if w16:
                    w16_text = w16.get_text(separator=' ', strip=True)
                    p_match = re.search(r'(?:₹|Rs\.?|INR)\s*(\d[\d,]*)(?:\s*/\s*([a-zA-Z]+))?', w16_text, re.I)
                    if p_match:
                        price_val = re.sub(r'[^\d]', '', p_match.group(1))[:10]
                        if p_match.group(2):
                            unit_val = self.clean_text(p_match.group(2), 30)

                    moq_match = re.search(r'Minimum Order Quantity[^\d]*(\d+)(?:\s*([a-zA-Z]+))?', w16_text, re.I)
                    if moq_match:
                        moq_val = moq_match.group(1)[:10]
                        if not unit_val and moq_match.group(2):
                            unit_val = self.clean_text(moq_match.group(2), 30)

                    for tr in w16.find_all('tr'):
                        tds = tr.find_all(['td', 'th'])
                        if len(tds) == 2:
                            k = tds[0].get_text(strip=True).rstrip(':')
                            v = tds[1].get_text(strip=True)
                            if k and v:
                                desc_parts.append(f"{k}: {v}")
                                if not moq_val and ('minimum order' in k.lower() or 'moq' in k.lower()):
                                    dm = re.search(r'(\d+)(?:\s*([a-zA-Z]+))?', v)
                                    if dm:
                                        moq_val = dm.group(1)[:10]
                                        if not unit_val and dm.group(2):
                                            unit_val = self.clean_text(dm.group(2), 30)

                    for p_tag in w16.find_all(['p', 'span']):
                        txt = p_tag.get_text(strip=True)
                        if len(txt) > 30 and 'approx. price' not in txt.lower() and 'get latest price' not in txt.lower():
                            if txt not in " ".join(desc_parts):
                                desc_parts.append(txt)

                full_desc = self.clean_text(" | ".join(desc_parts), 4000)
                if not full_desc:
                    full_desc = f"Standard {name} specifications provided by {self.company_name}."

                prods.append({
                    'Product Name ( max 100 characters)': name,
                    'Product Image1 Url': img1,
                    'Product Image2 Url': img2,
                    'Product Image3 Url': img3,
                    'Product Image4 Url': img4,
                    'Product Description ( max 4000 characters)': full_desc,
                    'Product Price ( max 10 Digits)': price_val,
                    'Product Unit type': unit_val,
                    'Product Minimum Order Quantity ( max 10 Digits)': moq_val,
                    'Product Group Name': gname
                })
            return prods

        prods = []
        for card in cards:
            title_el = card.find(['h2', 'h3']) or card.find(class_=lambda c: c and 'name' in str(c).lower())
            name = title_el.get_text(strip=True) if title_el else ""
            if not name or len(name) < 2:
                continue
            name = self.clean_text(name, 100)

            # Images
            candidate_images = []
            img_tag = card.find('img')
            if img_tag:
                # 1. Multi-image attribute
                multi_val = img_tag.get('data-multiimg') or ''
                if multi_val:
                    for u in multi_val.split(','):
                        u = u.strip()
                        if self.is_valid_image_url(u) and u not in candidate_images:
                            candidate_images.append(u)

                # 2. High-res image attributes
                for attr in ['data-bimg', 'dataimg', 'data-src', 'data-original', 'src']:
                    val = img_tag.get(attr)
                    if self.is_valid_image_url(val) and val not in candidate_images:
                        candidate_images.append(val)

            # Check gallery media in data-props
            gallery_div = card.find(attrs={'data-island': 'CategoryImageGallery'})
            if gallery_div and gallery_div.get('data-props'):
                try:
                    props = json.loads(gallery_div['data-props'])
                    for m in props.get('galleryMedia', []):
                        if m.get('type') == 'image':
                            u = m.get('stageSrc') or m.get('src') or m.get('thumb')
                            if self.is_valid_image_url(u) and u not in candidate_images:
                                candidate_images.append(u)
                except Exception:
                    pass

            # Check other img tags inside the card
            for img in card.find_all('img'):
                for attr in ['dataimg', 'data-bimg', 'data-src', 'data-original', 'src']:
                    val = img.get(attr)
                    if self.is_valid_image_url(val) and val not in candidate_images:
                        candidate_images.append(val)

            img1 = candidate_images[0] if len(candidate_images) > 0 else ""
            img2 = candidate_images[1] if len(candidate_images) > 1 else ""
            img3 = candidate_images[2] if len(candidate_images) > 2 else ""
            img4 = candidate_images[3] if len(candidate_images) > 3 else ""

            # Price & Unit
            price_val = ""
            unit_val = ""
            card_text = card.get_text(separator=' ', strip=True)
            p_match = re.search(r'(?:₹|Rs\.?|INR|Price)\s*(\d[\d,]*(?:\.\d+)?)(?:\s*(?:INR|Rs\.?)?\s*/\s*([a-zA-Z]+))?', card_text, re.I)
            if p_match:
                raw_num = p_match.group(1).replace(',', '')
                if raw_num.endswith('.00'):
                    raw_num = raw_num[:-3]
                price_val = raw_num[:10]
                if p_match.group(2):
                    unit_val = self.clean_text(p_match.group(2), 30)

            # MOQ
            moq_val = ""
            moq_match = re.search(r'(?:Minimum Order Quantity|MOQ)\s*:?\s*(\d+)(?:\s*([a-zA-Z]+))?', card_text, re.I)
            if moq_match:
                moq_val = moq_match.group(1)[:10]
                if not unit_val and moq_match.group(2):
                    unit_val = self.clean_text(moq_match.group(2), 30)

            # Specs & Description
            desc_parts = []
            tbl = card.find('table')
            if tbl:
                specs = []
                for tr in tbl.find_all('tr'):
                    tds = tr.find_all(['td', 'th'])
                    if len(tds) == 2:
                        k = tds[0].get_text(strip=True).rstrip(':')
                        v = tds[1].get_text(strip=True)
                        if k and v:
                            specs.append(f"{k}: {v}")
                            if not moq_val and ('minimum order' in k.lower() or 'moq' in k.lower()):
                                d_m = re.search(r'(\d+)(?:\s*([a-zA-Z]+))?', v)
                                if d_m:
                                    moq_val = d_m.group(1)[:10]
                                    if not unit_val and d_m.group(2):
                                        unit_val = self.clean_text(d_m.group(2), 30)
                if specs:
                    desc_parts.append("Specifications: " + "; ".join(specs))

            if not desc_parts:
                ul_specs = []
                for ul in card.select('ul.pro_details_list'):
                    lis = ul.find_all('li')
                    if len(lis) >= 2:
                        k = lis[0].get_text(strip=True).rstrip(':')
                        v = lis[1].get_text(strip=True)
                        if k and v:
                            ul_specs.append(f"{k}: {v}")
                if ul_specs:
                    desc_parts.append("Specifications: " + "; ".join(ul_specs))

            desc_el = card.find(class_=lambda c: c and any(k in str(c).lower() for k in ['desc', 'sdesc', 'det']))
            if desc_el:
                t = desc_el.get_text(separator=' ', strip=True)
                if t and t not in " ".join(desc_parts):
                    desc_parts.append(t)

            full_desc = self.clean_text(" | ".join(desc_parts), 4000)
            if not full_desc:
                full_desc = f"Standard {name} specifications provided by {self.company_name}."

            prods.append({
                'Product Name ( max 100 characters)': name,
                'Product Image1 Url': img1,
                'Product Image2 Url': img2,
                'Product Image3 Url': img3,
                'Product Image4 Url': img4,
                'Product Description ( max 4000 characters)': full_desc,
                'Product Price ( max 10 Digits)': price_val,
                'Product Unit type': unit_val,
                'Product Minimum Order Quantity ( max 10 Digits)': moq_val,
                'Product Group Name': gname
            })

        # Anchor-based card fallback (e.g. /productdetails/<slug> or /product/<slug> cards)
        if not prods:
            seen_hrefs = set()
            seen_names_on_page = set()
            for a in soup.find_all('a', href=True):
                href = a['href']
                if not any(k in href.lower() for k in ['/productdetails/', 'productdetails/', '/product/']):
                    continue
                full_p = urljoin(gurl, href).split('#')[0]
                if full_p in seen_hrefs:
                    continue
                seen_hrefs.add(full_p)

                card = a.parent.parent if (a.parent and a.parent.parent) else a.parent
                if not card:
                    continue

                raw_txt = card.get_text(' ', strip=True)
                raw_txt = re.sub(r'\b(view\s*more|read\s*more|get\s*quote|inquire\s*now)\b', '', raw_txt, flags=re.I).strip()
                heading = card.find(['h1', 'h2', 'h3', 'h4', 'h5', 'strong'])
                name = heading.get_text(' ', strip=True) if heading else raw_txt
                name = self.clean_text(name, 100)
                if not name or len(name) < 2 or name.lower() in seen_names_on_page:
                    continue
                seen_names_on_page.add(name.lower())

                candidate_images = []
                for img in card.find_all('img'):
                    for attr in ['data-src', 'data-original', 'src']:
                        val = img.get(attr)
                        if val:
                            abs_u = urljoin(gurl, val.strip())
                            abs_u = re.sub(r'(?<!:)//+', '/', abs_u)
                            if self.is_valid_image_url(abs_u) and abs_u not in candidate_images:
                                candidate_images.append(abs_u)

                img1 = candidate_images[0] if len(candidate_images) > 0 else ""
                img2 = candidate_images[1] if len(candidate_images) > 1 else ""
                img3 = candidate_images[2] if len(candidate_images) > 2 else ""
                img4 = candidate_images[3] if len(candidate_images) > 3 else ""

                prods.append({
                    'Product Name ( max 100 characters)': name,
                    'Product Image1 Url': img1,
                    'Product Image2 Url': img2,
                    'Product Image3 Url': img3,
                    'Product Image4 Url': img4,
                    'Product Description ( max 4000 characters)': f"{name} - {gname} by {self.company_name}."[:4000],
                    'Product Price ( max 10 Digits)': "",
                    'Product Unit type': "Piece",
                    'Product Minimum Order Quantity ( max 10 Digits)': "",
                    'Product Group Name': gname
                })

        return prods

    def _clean_html_block(self, raw_html):
        if not raw_html:
            return ""
        soup = BeautifulSoup(raw_html, 'html.parser')
        for br in soup.find_all('br'):
            br.replace_with(' ')
        for li in soup.find_all('li'):
            li.insert_before(' • ')
        txt = soup.get_text(separator=' ', strip=True)
        return re.sub(r'\s+', ' ', html.unescape(txt)).strip()

    def _try_woocommerce_store_api(self):
        parsed = urlparse(self.target_url)
        if not parsed.scheme or not parsed.netloc:
            return None
        origin = f"{parsed.scheme}://{parsed.netloc}"
        api_base = f"{origin}/wp-json/wc/store/v1/products"

        try:
            r1 = self.session.get(f"{api_base}?per_page=100&page=1", timeout=12)
            if r1.status_code != 200:
                return None
            first_batch = r1.json()
            if not isinstance(first_batch, list) or not first_batch or not isinstance(first_batch[0], dict):
                return None
            if 'name' not in first_batch[0] or 'images' not in first_batch[0]:
                return None
        except Exception:
            return None

        print(f"  [+] Detected WooCommerce Store API at {origin}")
        all_raw = list(first_batch)
        try:
            total_pages = int(r1.headers.get('X-WP-TotalPages') or 1)
        except Exception:
            total_pages = 1

        for page in range(2, min(total_pages + 1, 50)):
            try:
                rp = self.session.get(f"{api_base}?per_page=100&page={page}", timeout=12)
                if rp.status_code == 200:
                    batch = rp.json()
                    if isinstance(batch, list) and batch:
                        all_raw.extend(batch)
                    else:
                        break
                else:
                    break
            except Exception:
                break

        # Fetch category hierarchy
        cat_by_id = {}
        for cpage in range(1, 10):
            try:
                rc = self.session.get(f"{origin}/wp-json/wc/store/v1/products/categories?per_page=100&page={cpage}", timeout=12)
                if rc.status_code == 200:
                    cbatch = rc.json()
                    if isinstance(cbatch, list) and cbatch:
                        for c in cbatch:
                            cat_by_id[c['id']] = c
                        if len(cbatch) < 100:
                            break
                    else:
                        break
                else:
                    break
            except Exception:
                break

        name_freq = {}
        for cid, c in cat_by_id.items():
            cname = html.unescape(c.get('name', '')).strip()
            name_freq[cname.lower()] = name_freq.get(cname.lower(), 0) + 1

        def resolve_cat_label(cat_obj):
            cid = cat_obj.get('id')
            cinfo = cat_by_id.get(cid, cat_obj)
            cname = html.unescape(cinfo.get('name', '')).strip()
            parent_id = cinfo.get('parent', 0)
            if parent_id and parent_id in cat_by_id and name_freq.get(cname.lower(), 0) > 1:
                pname = html.unescape(cat_by_id[parent_id].get('name', '')).strip()
                # Shorten overly long parent prefix if needed
                pname_short = re.split(r'[–—-]', pname)[0].strip() if len(pname) > 30 else pname
                return f"{pname_short} - {cname}"
            return cname

        # Fallback taxonomy mapping via wp/v2/product (captures items omitted from Store API categories)
        wp_cat_fallback = {}
        for wpage in range(1, min(total_pages + 1, 50)):
            try:
                rw = self.session.get(f"{origin}/wp-json/wp/v2/product?per_page=100&page={wpage}&_fields=id,product_cat", timeout=12)
                if rw.status_code == 200:
                    wbatch = rw.json()
                    if isinstance(wbatch, list) and wbatch:
                        for wp_item in wbatch:
                            wp_cat_fallback[wp_item['id']] = wp_item.get('product_cat', [])
                        if len(wbatch) < 100:
                            break
                    else:
                        break
                else:
                    break
            except Exception:
                break

        prods = []
        for idx, p in enumerate(all_raw):
            name = self.clean_text(html.unescape(p.get('name', '')), 100)
            if not name:
                continue

            # Images (up to 4 valid CDN URLs)
            imgs = []
            for im in (p.get('images') or []):
                src = (im.get('src') or '').strip()
                if src.startswith('http') and 'data:' not in src and 'base64' not in src and 'placeholder' not in src.lower():
                    if src not in imgs:
                        imgs.append(src)
            img1 = imgs[0] if len(imgs) > 0 else ""
            img2 = imgs[1] if len(imgs) > 1 else ""
            img3 = imgs[2] if len(imgs) > 2 else ""
            img4 = imgs[3] if len(imgs) > 3 else ""

            # Description
            short_txt = self._clean_html_block(p.get('short_description', ''))
            long_txt = self._clean_html_block(p.get('description', ''))
            attr_parts = []
            for attr in (p.get('attributes') or []):
                aname = html.unescape(attr.get('name', '')).strip()
                terms = [html.unescape(t.get('name', '')).strip() for t in (attr.get('terms') or []) if t.get('name')]
                if aname and terms:
                    attr_parts.append(f"{aname}: {', '.join(terms)}")

            desc_segments = []
            if attr_parts:
                desc_segments.append(" | ".join(attr_parts))
            if short_txt:
                desc_segments.append(short_txt)
            if long_txt and long_txt != short_txt:
                desc_segments.append(long_txt)
            full_desc = self.clean_text(" | ".join(desc_segments), 4000)
            if not full_desc:
                full_desc = f"Standard {name} specifications provided by {self.company_name}."

            # Price
            price_val = ""
            prices_obj = p.get('prices') or {}
            raw_price = prices_obj.get('price')
            if raw_price is not None and str(raw_price).isdigit() and int(raw_price) > 0:
                minor = int(prices_obj.get('currency_minor_unit') or 2)
                num_val = int(raw_price) / (10 ** minor)
                price_val = str(int(num_val)) if num_val.is_integer() else f"{num_val:.2f}"
                price_val = price_val[:10]

            # Unit & MOQ
            unit_val = "Piece"
            u_match = re.search(r'(?:per|/)\s*(Piece|Meter|Roll|Set|Box|Pair|Unit|Pack|Kg)\b', full_desc, re.I)
            if u_match:
                unit_val = u_match.group(1).title()

            moq_val = ""
            moq_match = re.search(r'Minimum Order Quantity[^\d]*(\d+)', full_desc, re.I)
            if moq_match:
                moq_val = moq_match.group(1)[:10]
            else:
                add_cart = p.get('add_to_cart') or {}
                if isinstance(add_cart.get('minimum'), int) and add_cart['minimum'] > 1:
                    moq_val = str(add_cart['minimum'])[:10]

            # Category / Product Group Name (prefer leaf category, fallback to wp/v2 product_cat)
            cats = p.get('categories') or []
            if not cats and p.get('id') in wp_cat_fallback:
                cats = [cat_by_id[cid] for cid in wp_cat_fallback[p['id']] if cid in cat_by_id]

            gname = "General"
            if cats:
                parent_ids_in_list = {cat_by_id.get(c.get('id'), {}).get('parent', 0) for c in cats}
                leaf_cats = [c for c in cats if c.get('id') not in parent_ids_in_list]
                chosen = leaf_cats[0] if leaf_cats else cats[0]
                gname = self.clean_text(resolve_cat_label(chosen), 100) or "General"
                gurl = chosen.get('link') or f"{origin}/?cat={chosen.get('id')}"
                self.groups[gurl] = gname

            prods.append({
                'Product Name ( max 100 characters)': name,
                'Product Image1 Url': img1,
                'Product Image2 Url': img2,
                'Product Image3 Url': img3,
                'Product Image4 Url': img4,
                'Product Description ( max 4000 characters)': full_desc,
                'Product Price ( max 10 Digits)': price_val,
                'Product Unit type': unit_val,
                'Product Minimum Order Quantity ( max 10 Digits)': moq_val,
                'Product Group Name': gname
            })

        # Anchor-based card fallback (e.g. /productdetails/<slug> or /product/<slug> cards)
        if not prods:
            seen_hrefs = set()
            seen_names_on_page = set()
            for a in soup.find_all('a', href=True):
                href = a['href']
                if not any(k in href.lower() for k in ['/productdetails/', 'productdetails/', '/product/']):
                    continue
                full_p = urljoin(gurl, href).split('#')[0]
                if full_p in seen_hrefs:
                    continue
                seen_hrefs.add(full_p)

                card = a.parent.parent if (a.parent and a.parent.parent) else a.parent
                if not card:
                    continue

                raw_txt = card.get_text(' ', strip=True)
                raw_txt = re.sub(r'\b(view\s*more|read\s*more|get\s*quote|inquire\s*now)\b', '', raw_txt, flags=re.I).strip()
                heading = card.find(['h1', 'h2', 'h3', 'h4', 'h5', 'strong'])
                name = heading.get_text(' ', strip=True) if heading else raw_txt
                name = self.clean_text(name, 100)
                if not name or len(name) < 2 or name.lower() in seen_names_on_page:
                    continue
                seen_names_on_page.add(name.lower())

                candidate_images = []
                for img in card.find_all('img'):
                    for attr in ['data-src', 'data-original', 'src']:
                        val = img.get(attr)
                        if val:
                            abs_u = urljoin(gurl, val.strip())
                            abs_u = re.sub(r'(?<!:)//+', '/', abs_u)
                            if self.is_valid_image_url(abs_u) and abs_u not in candidate_images:
                                candidate_images.append(abs_u)

                img1 = candidate_images[0] if len(candidate_images) > 0 else ""
                img2 = candidate_images[1] if len(candidate_images) > 1 else ""
                img3 = candidate_images[2] if len(candidate_images) > 2 else ""
                img4 = candidate_images[3] if len(candidate_images) > 3 else ""

                prods.append({
                    'Product Name ( max 100 characters)': name,
                    'Product Image1 Url': img1,
                    'Product Image2 Url': img2,
                    'Product Image3 Url': img3,
                    'Product Image4 Url': img4,
                    'Product Description ( max 4000 characters)': f"{name} - {gname} by {self.company_name}."[:4000],
                    'Product Price ( max 10 Digits)': "",
                    'Product Unit type': "Piece",
                    'Product Minimum Order Quantity ( max 10 Digits)': "",
                    'Product Group Name': gname
                })

        return prods

    def _maybe_process_images(self):
        """Convert imimg.com / non-CORS image URLs to ImageKit URLs when enabled."""
        if not self.process_images or not self.products:
            return
        try:
            from image_url_processor import process_product_image_urls
            self.products, summary = process_product_image_urls(self.products)
            print(f"[*] ImageKit processing complete: {summary}")
        except Exception as e:
            print(f"[!] ImageKit processing warning: {e}")

    def parse_raw_html(self, html_text: str, source_url: str = ""):
        """Extract products directly from user-supplied HTML (bypasses server IP blocks)."""
        from dynamic_html_parser import DynamicHTMLParser
        parser = DynamicHTMLParser()
        parsed_prods, summary = parser.parse_html(html_text, source_url or self.target_url or "https://www.indiamart.com/")
        if summary.get("company_name"):
            self.company_name = summary["company_name"]
        if parsed_prods:
            self.products = parsed_prods
            for p in self.products:
                g = p.get("Product Group Name", "General")
                self.groups[g] = g
        return self.products

    def _try_next_data_extraction(self):
        """Extract clean structured products from Next.js __NEXT_DATA__ (IndiaMART custom domains)."""
        try:
            r = self._get(self.target_url, timeout=15)
            if r.status_code != 200:
                return []
            soup = BeautifulSoup(r.text, "html.parser")
            nd_script = soup.find("script", id="__NEXT_DATA__")
            if not nd_script or not nd_script.string:
                return []
            nd = json.loads(nd_script.string)
        except Exception:
            return []

        page_props = nd.get("props", {}).get("pageProps", {})
        company_data = page_props.get("companyData", {})
        data_block = company_data.get("DATA", {})
        if not isinstance(data_block, dict):
            return []

        if page_props.get("company_name"):
            self.company_name = self.clean_text(page_props["company_name"], 100)

        base_url = self.target_url if self.target_url.endswith("/") else self.target_url + "/"
        cat_map = {}
        prdnav = data_block.get("PRDNAV") or []
        if isinstance(prdnav, list):
            next_groups = {}
            for cat in prdnav:
                if isinstance(cat, dict) and cat.get("CAT_ID") is not None:
                    cname = self.clean_text(cat.get("CAT_NAME", ""), 100)
                    cat_map[str(cat["CAT_ID"])] = cname
                    cfile = cat.get("CATFLNAME") or ""
                    if cfile and cname:
                        next_groups[urljoin(base_url, cfile)] = cname
            if next_groups:
                self.groups = next_groups

        domain_alias = page_props.get("domainName") or ""
        if not domain_alias:
            parsed_u = urlparse(self.target_url)
            domain_alias = re.sub(r"^www\.", "", parsed_u.hostname or "", flags=re.I).replace(".", "-")

        raw_items = []
        is_category_page = (page_props.get("pagename") == "category")
        prdserv = data_block.get("PRDSERV") or []
        for item in prdserv:
            if not isinstance(item, dict):
                continue
            # Category pages store a list of category dicts with nested PRODLIST
            if isinstance(item.get("PRODLIST"), list):
                cname = self.clean_text(item.get("CAT_NAME", ""), 100)
                cfile = item.get("CATFLNAME") or ""
                if cname and cfile:
                    self.groups = {urljoin(base_url, cfile): cname}
                cat_items = list(item["PRODLIST"])

                # Fetch remaining paginated items via /api/view_more when CAT_PRD_COUNT > len(cat_items)
                try:
                    total_count = int(item.get("CAT_PRD_COUNT") or item.get("MAXI_CAT_PRD_COUNT") or 0)
                except (ValueError, TypeError):
                    total_count = 0
                if total_count > len(cat_items) and cfile and domain_alias and len(cat_items) >= 40:
                    start_idx = len(cat_items)
                    page_size = 40
                    origin = f"{urlparse(base_url).scheme}://{urlparse(base_url).netloc}"
                    while start_idx < total_count:
                        try:
                            vm_url = (
                                f"{origin}/api/view_more"
                                f"?category={quote(cfile)}"
                                f"&strt_idx={start_idx}&end_idx={start_idx + page_size - 1}"
                                f"&domain_alias={quote(domain_alias)}"
                            )
                            vr = self._get(vm_url, timeout=15)
                            if vr.status_code != 200:
                                break
                            vjson = vr.json()
                            vps = (vjson.get("DATA") or {}).get("PRDSERV") or []
                            more_rows = (vps[0].get("PRODLIST") if vps and isinstance(vps[0], dict) else []) or []
                            if not more_rows:
                                break
                            cat_items.extend(more_rows)
                            start_idx += len(more_rows)
                            if len(more_rows) < page_size:
                                break
                        except Exception:
                            break

                for sub in cat_items:
                    if isinstance(sub, dict):
                        raw_items.append((sub, cname))
            else:
                raw_items.append((item, ""))

        if not is_category_page and isinstance(prdnav, list):
            for cat in prdnav:
                if not isinstance(cat, dict):
                    continue
                cname = self.clean_text(cat.get("CAT_NAME", ""), 100)
                for item in (cat.get("PRODLIST") or []):
                    if isinstance(item, dict):
                        raw_items.append((item, cname))

        if not raw_items:
            return []

        prods = []
        seen_ids = set()
        seen_names = set()
        for item, fallback_cat in raw_items:
            name = self.clean_text(item.get("ITEM_NAME") or item.get("PC_ITEM_DISPLAY_NAME") or "", 100)
            if not name:
                continue
            item_id = str(item.get("ITEM_ID") or "").strip()
            nkey = name.lower()
            if item_id:
                if item_id in seen_ids:
                    continue
                seen_ids.add(item_id)
            else:
                if nkey in seen_names:
                    continue
                seen_names.add(nkey)

            imgs = []
            for k in ("ITEM_BIMG_500X500", "ITEM_IMG_BIMG", "ITEM_IMG_1000X1000", "ITEM_IMG_SMALL", "PC_ITEM_IMG_SMALL", "ITEM_SIMG"):
                u = item.get(k)
                if u and self.is_valid_image_url(u):
                    full_u = urljoin(base_url, u)
                    if full_u not in imgs:
                        imgs.append(full_u)
                        break
            bulk_img = item.get("PRD_BULK_IMG")
            if isinstance(bulk_img, str) and bulk_img.strip().startswith("["):
                try:
                    import ast
                    bulk_img = ast.literal_eval(bulk_img)
                except Exception:
                    bulk_img = []
            if isinstance(bulk_img, list):
                for b_row in bulk_img:
                    if not isinstance(b_row, dict):
                        continue
                    for bk in ("PC_ITEM_IMAGE_500X500", "PC_ITEM_IMAGE_1000X1000", "PC_IMG_SMALL_250X250", "PC_IMG_SMALL_125X125"):
                        bu = b_row.get(bk)
                        if bu and self.is_valid_image_url(bu):
                            full_bu = urljoin(base_url, bu)
                            if full_bu not in imgs:
                                imgs.append(full_bu)
                                break
                    if len(imgs) >= 4:
                        break
            while len(imgs) < 4:
                imgs.append("")

            fob_price = str(item.get("PC_ITEM_FOB_PRICE") or "").strip()
            price_val = self.clean_digits(fob_price, 10)
            if not price_val and item.get("PC_ITEM_PRICE_F"):
                pm = re.search(r"([\d,]+(?:\.\d{1,2})?)(?:\s*(Lakh|Lac|Lakhs|Crore|Cr))?", str(item["PC_ITEM_PRICE_F"]), re.I)
                if pm:
                    try:
                        num = float(pm.group(1).replace(",", ""))
                        mult = (pm.group(2) or "").lower()
                        if mult in ("lakh", "lac", "lakhs"):
                            num *= 100000
                        elif mult in ("crore", "cr"):
                            num *= 10000000
                        price_val = str(int(round(num)))[:10]
                    except ValueError:
                        pass

            unit_val = self.clean_text(item.get("PC_ITEM_MOQ_UNIT_TYPE") or "", 20) or "Piece"
            moq_val = self.clean_digits(item.get("PC_ITEM_MIN_ORDER_QUANTITY") or "", 10)
            gname = cat_map.get(str(item.get("CAT_ID") or "")) or fallback_cat or "General"

            raw_desc = item.get("ITEM_SDESC") or ""
            if raw_desc:
                desc_unescaped = html.unescape(str(raw_desc))
                full_desc = self.clean_text(BeautifulSoup(desc_unescaped, "html.parser").get_text(" ", strip=True), 4000)
            else:
                full_desc = self.clean_text(item.get("PC_ITEM_DISPLAY_NAME") or f"{name} - {gname} by {self.company_name}.", 4000)

            prods.append({
                "Product Name ( max 100 characters)": name,
                "Product Image1 Url": imgs[0],
                "Product Image2 Url": imgs[1],
                "Product Image3 Url": imgs[2],
                "Product Image4 Url": imgs[3],
                "Product Description ( max 4000 characters)": full_desc,
                "Product Price ( max 10 Digits)": price_val,
                "Product Unit type": unit_val,
                "Product Minimum Order Quantity ( max 10 Digits)": moq_val,
                "Product Group Name": gname,
            })

        return prods

    def run(self):
        # Check Next.js __NEXT_DATA__ first (IndiaMART custom domains)
        next_products = self._try_next_data_extraction()
        if next_products:
            self.products = next_products
            self._maybe_process_images()
            print(f"\n[+] Extracted {len(self.products)} products across {len(self.groups)} groups via __NEXT_DATA__.")
            self.export_excel()
            return self.products

        self.discover_groups()
        if self.blocked_reason:
            return []

        # Check WooCommerce Store API for dynamic WordPress / WooCommerce sites
        wc_products = self._try_woocommerce_store_api()
        if wc_products:
            self.products = wc_products
            self._maybe_process_images()
            print(f"\n[+] Extracted {len(self.products)} products across {len(self.groups)} groups via WooCommerce API.")
            self.export_excel()
            return self.products

        if not self.groups:
            # Generic HTML single-page dynamic parser fallback
            try:
                from dynamic_html_parser import DynamicHTMLParser
                r_page = self.session.get(self.target_url, timeout=15)
                if r_page.status_code == 200:
                    parser = DynamicHTMLParser()
                    parsed_prods, _ = parser.parse_html(r_page.text, self.target_url)
                    if parsed_prods:
                        self.products = parsed_prods
                        for p in self.products:
                            g = p.get('Product Group Name', 'General')
                            self.groups[g] = g
                        self._maybe_process_images()
                        self.export_excel()
                        return self.products
            except Exception as e:
                print(f"[!] DynamicHTMLParser fallback warning: {e}")

            print("[!] No product groups could be identified.")
            return []

        all_products = []
        total_g = len(self.groups)
        for idx, (gurl, gname) in enumerate(self.groups.items(), 1):
            g_prods = self.parse_group_page(gurl, gname)
            msg = f"[{idx}/{total_g}] {gname}: {len(g_prods)} products extracted"
            print(msg)
            all_products.extend(g_prods)
            if self.progress_cb:
                try:
                    self.progress_cb(msg, idx, total_g, len(all_products))
                except Exception:
                    pass
            time.sleep(0.7 if 'indiamart.com' in self.target_url.lower() else 0.1)

        self.products = all_products
        self._maybe_process_images()
        print(f"\n[+] Total products extracted across {len(self.groups)} groups: {len(self.products)}")
        self.export_excel()
        return self.products

    def export_excel(self):
        if not self.products:
            print("[!] No products to export.")
            return

        headers = [
            "Product Name ( max 100 characters)",
            "Product Image1 Url",
            "Product Image2 Url",
            "Product Image3 Url",
            "Product Image4 Url",
            "Product Description ( max 4000 characters)",
            "Product Price ( max 10 Digits)",
            "Product Unit type",
            "Product Minimum Order Quantity ( max 10 Digits)",
            "Product Group Name"
        ]

        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Product Group Report"
        ws.append(headers)

        header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
        header_fill = PatternFill(start_color="1E3A8A", end_color="1E3A8A", fill_type="solid")
        regular_font = Font(name="Calibri", size=10, color="000000")
        center_align = Alignment(horizontal="center", vertical="center")
        left_align = Alignment(horizontal="left", vertical="center", wrap_text=True)
        desc_align = Alignment(horizontal="left", vertical="top", wrap_text=True)

        thin_border = Border(
            left=Side(style='thin', color='D1D5DB'),
            right=Side(style='thin', color='D1D5DB'),
            top=Side(style='thin', color='D1D5DB'),
            bottom=Side(style='thin', color='D1D5DB')
        )

        for col_num in range(1, 11):
            cell = ws.cell(row=1, column=col_num)
            cell.font = header_font
            cell.fill = header_fill
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

        export_products = deduplicate_export_rows(self.products)
        removed = len(self.products) - len(export_products)
        if removed > 0:
            print(f"[*] File generation: removed {removed} duplicate rows matching Column A, B & C ({len(export_products)} rows written)")

        for row_idx, p in enumerate(export_products, 2):
            row_data = [p.get(h, "") for h in headers]
            ws.append(row_data)
            for col_idx in range(1, 11):
                cell = ws.cell(row=row_idx, column=col_idx)
                cell.font = regular_font
                cell.border = thin_border
                if col_idx in [7, 8, 9, 10]:
                    cell.alignment = center_align
                elif col_idx == 6:
                    cell.alignment = desc_align
                elif col_idx in [2, 3, 4, 5]:
                    cell.alignment = Alignment(horizontal="left", vertical="center")
                else:
                    cell.alignment = left_align

        ws.freeze_panes = "A2"
        ws.auto_filter.ref = f"A1:J{len(export_products) + 1}"
        ws.row_dimensions[1].height = 28
        for r in range(2, len(export_products) + 2):
            ws.row_dimensions[r].height = 22

        widths = {1: 32, 2: 28, 3: 28, 4: 28, 5: 28, 6: 55, 7: 16, 8: 14, 9: 18, 10: 28}
        for col_idx, width in widths.items():
            ws.column_dimensions[get_column_letter(col_idx)].width = width

        if not self.output_path:
            clean_name = re.sub(r'[^\w\-_]', '_', self.company_name).strip('_')
            self.output_path = f"{clean_name}_Product_Group_Audit_Report.xlsx"

        wb.save(self.output_path)
        print(f"[+] Saved Excel audit report to: {os.path.abspath(self.output_path)}")

# Alias for backward compatibility
ProductGroupAuditScraper = UniversalProductGroupAuditor

if __name__ == '__main__':
    url = sys.argv[1] if len(sys.argv) > 1 else "https://www.super-welds.com/"
    auditor = UniversalProductGroupAuditor(url, process_images=True)
    auditor.run()
