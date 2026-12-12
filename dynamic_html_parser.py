"""
Dynamic AI-Assisted HTML Scraper & Parser Engine
Adaptive DOM parser capable of structural clustering, schema detection,
dynamic card discovery, semantic field extraction, and confidence scoring.
"""

import re
import json
import uuid
import logging
from urllib.parse import urljoin, urlparse
from typing import List, Dict, Any, Tuple, Optional
from bs4 import BeautifulSoup, Tag

logger = logging.getLogger("DynamicHTMLParser")
if not logger.handlers:
    handler = logging.StreamHandler()
    handler.setFormatter(logging.Formatter("[%(levelname)s] %(asctime)s - %(message)s"))
    logger.addHandler(handler)
    logger.setLevel(logging.INFO)

PRICE_REGEX = re.compile(r"(?:₹|Rs\.?|INR|\$|€|£)\s*([\d,]+(?:\.\d{1,2})?)", re.I)
MOQ_REGEX = re.compile(r"(?:MOQ|Minimum Order Quantity|Min Order|Min Qty)\s*[:\-]?\s*(\d+)\s*([a-zA-Z]+)?", re.I)
UNIT_REGEX = re.compile(r"/\s*([a-zA-Z]+(?:\s+[a-zA-Z]+)?)", re.I)


class DynamicHTMLParser:
    def __init__(self, session_id: Optional[str] = None):
        self.session_id = session_id or str(uuid.uuid4())
        self.report_id = f"RPT-HTML-{int(uuid.uuid1().time_low)}-{self.session_id[:8]}"
        self.warnings: List[str] = []
        self.errors: List[str] = []

    @staticmethod
    def _clean_text(s: Any, max_len: Optional[int] = None) -> str:
        if not s:
            return ""
        cleaned = re.sub(r"\s+", " ", str(s)).strip()
        if max_len:
            cleaned = cleaned[:max_len]
        return cleaned

    @staticmethod
    def _is_valid_image(url: str) -> bool:
        if not url or not isinstance(url, str):
            return False
        clean = url.strip().lower()
        if clean.startswith("data:") or "base64" in clean:
            return False
        if clean.endswith((".svg", ".gif")) and ("1x1" in clean or "placeholder" in clean or "spacer" in clean):
            return False
        return True

    @staticmethod
    def _extract_image_url(el: Tag, base_url: str) -> str:
        if not el:
            return ""
        for attr in ("data-high-res-src", "data-zoom-image", "data-bimg", "data-original", "data-src", "src"):
            val = el.get(attr)
            if val and DynamicHTMLParser._is_valid_image(val):
                if val.startswith("//"):
                    return f"https:{val}"
                return urljoin(base_url, val)
        # Check srcset
        srcset = el.get("srcset")
        if srcset:
            parts = [p.strip().split(" ")[0] for p in srcset.split(",") if p.strip()]
            if parts and DynamicHTMLParser._is_valid_image(parts[-1]):
                val = parts[-1]
                return f"https:{val}" if val.startswith("//") else urljoin(base_url, val)
        return ""

    def _extract_company_name(self, soup: BeautifulSoup, base_url: str) -> str:
        """Extracts genuine seller company name without generic role words."""
        # 1. Check title tag
        if soup.title and soup.title.string:
            title_text = soup.title.string.strip()
            # Regex matching 'by <Company>' or '<Company> -'
            m = re.search(r"by\s+([^,|-]+)", title_text, re.I)
            if m:
                cand = m.group(1).strip()
                if cand.lower() not in ("wholesaler", "trader", "manufacturer", "supplier", "distributor", "exporter"):
                    return cand

            parts = [p.strip() for p in re.split(r"[-|–—]", title_text) if p.strip()]
            for p in parts:
                if p.lower() not in ("wholesaler", "trader", "manufacturer", "supplier", "distributor", "exporter", "home", "products"):
                    if len(p) > 3 and not re.search(r"\b(price|catalogue|directory|india)\b", p, re.I):
                        return p

        # 2. Check meta tags
        og_site = soup.find("meta", property="og:site_name")
        if og_site and og_site.get("content"):
            return og_site["content"].strip()

        # 3. Fallback to URL path slug
        path_slug = [p for p in urlparse(base_url).path.strip("/").split("/") if p]
        if path_slug:
            cand = path_slug[0].replace("-", " ").replace("_", " ").title()
            if cand.lower() not in ("products", "catalog", "index"):
                return cand

        return "Catalogue"

    def _extract_json_ld_products(self, soup: BeautifulSoup, base_url: str) -> List[Dict[str, Any]]:
        """Extracts products from schema.org JSON-LD structured data."""
        products = []
        for script in soup.find_all("script", type="application/ld+json"):
            try:
                data = json.loads(script.string or "{}")
                items = data if isinstance(data, list) else [data]
                for item in items:
                    t = item.get("@type", "")
                    if t == "Product":
                        p = self._normalize_schema_product(item, base_url)
                        if p:
                            products.append(p)
                    elif t in ("ItemList", "Carousel") and "itemListElement" in item:
                        for elem in item["itemListElement"]:
                            sub = elem.get("item") or elem
                            if isinstance(sub, dict) and sub.get("@type") == "Product":
                                p = self._normalize_schema_product(sub, base_url)
                                if p:
                                    products.append(p)
            except Exception:
                continue
        return products

    def _normalize_schema_product(self, item: dict, base_url: str) -> Optional[Dict[str, Any]]:
        name = self._clean_text(item.get("name"), 100)
        if not name:
            return None

        # Image extraction
        imgs = item.get("image", [])
        if isinstance(imgs, str):
            imgs = [imgs]
        clean_imgs = [urljoin(base_url, u) for u in imgs if self._is_valid_image(u)]
        while len(clean_imgs) < 4:
            clean_imgs.append("")

        # Offers extraction
        offers = item.get("offers", {})
        if isinstance(offers, list) and offers:
            offers = offers[0]
        price = ""
        if isinstance(offers, dict):
            raw_p = str(offers.get("price", "") or "")
            price = re.sub(r"[^\d]", "", raw_p)[:10]

        desc = self._clean_text(item.get("description", ""), 4000)
        category = self._clean_text(item.get("category", "") or "General", 100)

        return {
            "Product Name ( max 100 characters)": name,
            "Product Image1 Url": clean_imgs[0],
            "Product Image2 Url": clean_imgs[1],
            "Product Image3 Url": clean_imgs[2],
            "Product Image4 Url": clean_imgs[3],
            "Product Description ( max 4000 characters)": desc,
            "Product Price ( max 10 Digits)": price,
            "Product Unit type": "Piece",
            "Product Minimum Order Quantity ( max 10 Digits)": "",
            "Product Group Name": category,
            "confidence_score": 0.95
        }

    def _cluster_dom_product_cards(self, soup: BeautifulSoup) -> List[Tag]:
        """
        Dynamically clusters DOM elements to find product listing cards
        without relying on hardcoded class names. Supports div, article, li, tr, etc.
        """
        # Candidate container tags
        candidate_tags = ["article", "div", "li", "section", "tr"]
        best_cluster = []
        best_score = -1

        for tag_name in candidate_tags:
            containers = soup.find_all(tag_name)
            # Group containers by (parent_tag, class_tuple)
            groups_map: Dict[Tuple[str, Tuple[str, ...]], List[Tag]] = {}
            for c in containers:
                parent_tag = c.parent.name if c.parent else ""
                cls_tuple = tuple(sorted(c.get("class") or []))
                groups_map.setdefault((parent_tag, cls_tuple), []).append(c)

            for key, group in groups_map.items():
                if len(group) < 2 or len(group) > 500:
                    continue

                # Score this cluster based on product signals
                score = 0
                for el in group[:10]:
                    # Presence of heading or title-like element
                    if el.find(["h1", "h2", "h3", "h4", "h5", "h6", "strong", "b", "a"]):
                        score += 3
                    # Presence of image
                    if el.find("img"):
                        score += 3
                    # Presence of price pattern
                    if PRICE_REGEX.search(el.get_text()):
                        score += 5

                avg_score = score / min(len(group), 10)
                if avg_score > best_score and avg_score >= 3.5:
                    best_score = avg_score
                    best_cluster = group

        return best_cluster

    def parse_html(self, html_text: str, base_url: str) -> Tuple[List[Dict[str, Any]], Dict[str, Any]]:
        """
        Executes multi-strategy resilient product extraction across HTML content.
        """
        self.warnings.clear()
        self.errors.clear()
        soup = BeautifulSoup(html_text, "html.parser")
        company_name = self._extract_company_name(soup, base_url)

        products = []
        seen_names = set()

        # Strategy 1: Schema.org JSON-LD
        json_products = self._extract_json_ld_products(soup, base_url)
        for p in json_products:
            key = p["Product Name ( max 100 characters)"].lower()
            if key not in seen_names:
                seen_names.add(key)
                products.append(p)

        # Strategy 2: IndiaMART window.__COMPANY_DATA__ or __PRELOADED_STATE__
        for script in soup.find_all("script"):
            s_text = script.string or ""
            if "__COMPANY_DATA__" in s_text:
                m = re.search(r"window\.__COMPANY_DATA__\s*=\s*(\{.*?\});", s_text, re.DOTALL)
                if m:
                    try:
                        cdata = json.loads(m.group(1))
                        # Parse preloaded products if present
                        if "products" in cdata:
                            for raw_p in cdata["products"]:
                                p_name = self._clean_text(raw_p.get("name") or raw_p.get("title"), 100)
                                if p_name and p_name.lower() not in seen_names:
                                    seen_names.add(p_name.lower())
                                    products.append({
                                        "Product Name ( max 100 characters)": p_name,
                                        "Product Image1 Url": raw_p.get("img_url", ""),
                                        "Product Image2 Url": "",
                                        "Product Image3 Url": "",
                                        "Product Image4 Url": "",
                                        "Product Description ( max 4000 characters)": self._clean_text(raw_p.get("desc", ""), 4000),
                                        "Product Price ( max 10 Digits)": str(raw_p.get("price", ""))[:10],
                                        "Product Unit type": raw_p.get("unit", "Piece"),
                                        "Product Minimum Order Quantity ( max 10 Digits)": str(raw_p.get("moq", ""))[:10],
                                        "Product Group Name": raw_p.get("group_name", "General"),
                                        "confidence_score": 0.95
                                    })
                    except Exception:
                        pass

        # Strategy 3: Dynamic DOM Tree Clustering & Semantic Card Parsing
        cards = self._cluster_dom_product_cards(soup)

        # If clustering didn't pick up enough cards, fallback to classic semantic selectors
        if len(cards) < 2:
            card_selectors = [
                "article.udg-category-item",
                "article[class*='category-item']",
                ".prdCardNew",
                ".w15",
                ".category-product-list article",
                "article[id]",
                ".prd-card",
                ".product-card",
                ".product-item"
            ]
            for sel in card_selectors:
                found = soup.select(sel)
                if len(found) >= 2:
                    cards = found
                    break

        # Process detected cards
        for idx, card in enumerate(cards, start=1):
            # Extract product title
            title_el = card.select_one("h2, h3, h4, .prd-name, .title, .product-title, a[title], [class*='title'], [class*='name']")
            raw_title = ""
            if title_el:
                raw_title = title_el.get("title") or title_el.get_text(strip=True)
            if not raw_title:
                # Look for anchor containing text
                a_tag = card.find("a", href=True)
                if a_tag:
                    raw_title = a_tag.get_text(strip=True)

            name = self._clean_text(raw_title, 100)
            if not name or len(name) < 3:
                continue

            # Skip if title equals company name or noise
            if name.lower() in (company_name.lower(), "contact supplier", "get best quote", "view details"):
                continue

            if name.lower() in seen_names:
                continue
            seen_names.add(name.lower())

            # Extract images (inspect multi-image attributes)
            extracted_imgs = []
            # Check data-multiimg
            multi_attr = card.get("data-multiimg") or card.get("data-images")
            if multi_attr:
                try:
                    multi_list = json.loads(multi_attr) if multi_attr.startswith("[") else multi_attr.split(",")
                    for u in multi_list:
                        u_str = str(u).strip()
                        if self._is_valid_image(u_str):
                            extracted_imgs.append(urljoin(base_url, u_str))
                except Exception:
                    pass

            # Inspect all img tags in card
            for img in card.find_all("img"):
                img_url = self._extract_image_url(img, base_url)
                if img_url and img_url not in extracted_imgs:
                    extracted_imgs.append(img_url)

            while len(extracted_imgs) < 4:
                extracted_imgs.append("")

            # Extract price and unit
            card_text = card.get_text(separator=" ", strip=True)
            price_el = card.select_one(".prc, .price, .prd-price, .amount, [class*='price'], span[class*='prc'], .f-p, .prc-val, .cost")
            raw_p = ""
            if price_el:
                raw_p = price_el.get_text(separator=" ", strip=True)
                raw_p = re.sub(r"(Get Latest Price|Ask Price|Request Callback|Get Best Quote|Contact Supplier)", "", raw_p, flags=re.I).strip()
                raw_p = re.sub(r"\s+", " ", raw_p)

            price_match = PRICE_REGEX.search(raw_p or card_text)
            price_digits = ""
            unit_val = ""
            if price_match:
                if not raw_p:
                    raw_p = price_match.group(0)
                raw_num = price_match.group(1).replace(",", "")
                price_digits = raw_num.split(".")[0][:10]

            unit_match = UNIT_REGEX.search(card_text)
            if unit_match:
                unit_val = self._clean_text(unit_match.group(1), 20)
            if not unit_val and "piece" in card_text.lower():
                unit_val = "Piece"
            elif not unit_val and "meter" in card_text.lower():
                unit_val = "Meter"
            elif not unit_val and "kg" in card_text.lower():
                unit_val = "Kg"

            # Extract MOQ
            moq_digits = ""
            moq_match = MOQ_REGEX.search(card_text)
            if moq_match:
                moq_digits = moq_match.group(1)[:10]

            # Extract description
            desc_el = card.select_one(".desc, .description, .prd-desc, p, [class*='desc']")
            desc_text = self._clean_text(desc_el.get_text(strip=True) if desc_el else "", 4000)

            # Determine product group
            group_name = ""
            # Check ancestor category heading
            cat_header = card.find_previous(["h1", "h2", "h3", ".category-heading", "[class*='cat-head']"])
            if cat_header:
                cat_text = self._clean_text(cat_header.get_text(strip=True))
                if cat_text and cat_text.lower() != company_name.lower():
                    group_name = cat_text

            if not group_name:
                # Infer from product name keywords
                group_name = name.split()[0] if name else "General"

            # Confidence score
            conf = 0.6
            if name:
                conf += 0.15
            if extracted_imgs[0]:
                conf += 0.15
            if price_digits:
                conf += 0.10

            # Extract SKU / Product ID
            sku = card.get("id") or card.get("data-itemid") or card.get("data-id")
            if not sku:
                a_prod = card.find("a", href=lambda h: h and ("proddetail" in h or "/p/" in h or ".html" in h))
                if a_prod and a_prod.get("href"):
                    m = re.search(r"-(\d{6,})\.html", a_prod["href"])
                    if m:
                        sku = m.group(1)
            if not sku:
                sku = f"SKU-{idx:03d}"

            # Extract specifications
            specs = {}
            for tr in card.find_all("tr"):
                tds = tr.find_all(["td", "th"])
                if len(tds) == 2:
                    k = tds[0].get_text(strip=True).rstrip(":")
                    v = tds[1].get_text(strip=True)
                    if k and v:
                        specs[k] = v

            for row in card.select("ul.specs li, .desc li, li[class*='spec'], .spec-item, .p-spec, dl dd"):
                if row.find(["li", "table", "ul"]):
                    continue
                text = row.get_text(strip=True)
                if ":" in text:
                    k, v = text.split(":", 1)
                    k = k.strip()
                    v = v.strip()
                    if k and v and k not in specs:
                        specs[k] = v

            products.append({
                "product_id": sku,
                "raw_price": raw_p,
                "specifications": specs,
                "Product Name ( max 100 characters)": name,
                "Product Image1 Url": extracted_imgs[0],
                "Product Image2 Url": extracted_imgs[1],
                "Product Image3 Url": extracted_imgs[2],
                "Product Image4 Url": extracted_imgs[3],
                "Product Description ( max 4000 characters)": desc_text,
                "Product Price ( max 10 Digits)": price_digits,
                "Product Unit type": unit_val or "Piece",
                "Product Minimum Order Quantity ( max 10 Digits)": moq_digits,
                "Product Group Name": group_name,
                "confidence_score": round(min(1.0, conf), 2)
            })

        summary = {
            "success": True,
            "session_id": self.session_id,
            "report_id": self.report_id,
            "company_name": company_name,
            "products_discovered": len(products),
            "cards_detected": len(cards),
            "warnings_count": len(self.warnings),
            "warnings": self.warnings
        }

        return products, summary
