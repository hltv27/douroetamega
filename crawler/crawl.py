"""Crawl de turismo.douroetamega.pt: guarda o HTML de todas as páginas internas.

Uso: python3 crawl.py <pasta_saida>
"""
import hashlib
import json
import os
import re
import sys
import time
from collections import deque
from concurrent.futures import ThreadPoolExecutor
from urllib.parse import urljoin, urlparse, urlunparse, parse_qsl, urlencode

import requests
from bs4 import BeautifulSoup

HOST = "turismo.douroetamega.pt"
BASE = f"https://{HOST}"
START = [BASE + "/turismo", BASE + "/mapa-do-site", BASE + "/"]

SKIP_PREFIX = (
    "/assets/", "/thumbs/", "/ambt2/", "/images/", "/s.gif", "/downloads/",
    "/pages/492", "/area-de-visitante", "/personalizar-cookies", "/users/",
)
SKIP_EXT = re.compile(r"\.(jpe?g|png|gif|svg|webp|pdf|kml|kmz|gpx|zip|docx?|xlsx?|pptx?|mp4|mp3|ico|css|js|woff2?)$", re.I)
KEEP_QUERY = {"geo_article_id", "page", "pagina", "p"}

S = requests.Session()
S.headers["User-Agent"] = "Mozilla/5.0 (compatible; site-inventory-crawler/1.0)"


def norm(u):
    p = urlparse(u)
    q = [(k, v) for k, v in parse_qsl(p.query) if k in KEEP_QUERY or k.endswith("_page")]
    path = p.path.rstrip("/") or "/"
    return urlunparse(("https", HOST, path, "", urlencode(sorted(q)), ""))


def crawlable(u):
    p = urlparse(u)
    if p.scheme not in ("http", "https") or p.netloc != HOST:
        return False
    if p.path.startswith(SKIP_PREFIX) or SKIP_EXT.search(p.path):
        return False
    return True


def fetch(u):
    for attempt in range(4):
        try:
            r = S.get(u, timeout=40)
            return r.status_code, r.url, r.headers.get("content-type", ""), r.text
        except requests.RequestException as e:
            err = str(e)
            time.sleep(2 * (attempt + 1))
    return 0, u, "", "ERRO: " + err


def main(out):
    os.makedirs(os.path.join(out, "html"), exist_ok=True)
    seen, queue, index = set(), deque(), []
    for s in START:
        n = norm(s)
        seen.add(n)
        queue.append(n)
    with ThreadPoolExecutor(max_workers=6) as ex:
        while queue:
            batch = [queue.popleft() for _ in range(min(len(queue), 24))]
            for u, (code, final, ctype, text) in zip(batch, ex.map(fetch, batch)):
                fname = hashlib.sha1(u.encode()).hexdigest()[:16] + ".html"
                rec = {"url": u, "final_url": final, "status": code, "ctype": ctype, "file": fname}
                index.append(rec)
                if code != 200 or "html" not in ctype:
                    continue
                with open(os.path.join(out, "html", fname), "w", encoding="utf-8") as f:
                    f.write(text)
                soup = BeautifulSoup(text, "lxml")
                # Listagens paginadas (12 itens/página): pedir a página seguinte
                # enquanto a atual tiver itens.
                cur = dict(parse_qsl(urlparse(u).query))
                for w in soup.select("div.widget[id]"):
                    m = re.fullmatch(r"([a-z_]+_list)_(\d+)", w["id"])
                    if not m or not w.select("a.wm_link_wrapper, li a[href]"):
                        continue
                    if not w.select("a.wm_link_wrapper"):
                        continue
                    key = f"{w['id']}_page"
                    nxt = int(cur.get(key, "1")) + 1
                    base = urlparse(u)
                    q = [(k, v) for k, v in parse_qsl(base.query) if k != key] + [(key, str(nxt))]
                    n = norm(urlunparse(base._replace(query=urlencode(q))))
                    if n not in seen:
                        seen.add(n)
                        queue.append(n)
                for a in soup.find_all("a", href=True):
                    h = a["href"].strip()
                    if h.startswith(("mailto:", "tel:", "phone:", "javascript:", "#")) or "' +" in h:
                        continue
                    absu = urljoin(final, h)
                    if not crawlable(absu):
                        continue
                    n = norm(absu)
                    if n not in seen:
                        seen.add(n)
                        queue.append(n)
            print(f"feitas={len(index)} fila={len(queue)}", flush=True)
            time.sleep(0.3)
    with open(os.path.join(out, "index.json"), "w", encoding="utf-8") as f:
        json.dump(index, f, ensure_ascii=False, indent=1)


if __name__ == "__main__":
    main(sys.argv[1])
