"""Extrai todos os dados do crawl e gera o Excel + descarrega fotografias e KML.

Uso: python3 parse.py <pasta_crawl> <pasta_saida>
"""
import json
import os
import re
import sys
import time
from collections import OrderedDict, defaultdict
from concurrent.futures import ThreadPoolExecutor
from urllib.parse import urljoin, urlparse, unquote

import requests
from bs4 import BeautifulSoup
from openpyxl import Workbook
from openpyxl.drawing.image import Image as XLImage
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from PIL import Image

BASE = "https://turismo.douroetamega.pt"
S = requests.Session()
S.headers["User-Agent"] = "Mozilla/5.0 (compatible; site-inventory-crawler/1.0)"
NESTED = {"nearby_list", "suggestions", "related", "articles", "opinions", "comments"}
SKIP_FIELDS = {"add_to_my_visit", "visited_button", "add_photo", "facebook_like", "add_comment",
               "google_map_icon", "thumbnail", "image", "coordinates", "categories_list", "text",
               "title", "gps"}
FILE_EXT = re.compile(r"\.(pdf|docx?|xlsx?|pptx?|zip|kmz?|gpx|mp3|mp4)(\?|$)", re.I)


def clean(t):
    t = re.sub(r"[ \t\xa0]+", " ", t or "")
    t = re.sub(r"\n\s*\n+", "\n", t)
    return t.strip()


def rich_text(el):
    if el is None:
        return ""
    el = BeautifulSoup(str(el), "lxml")
    for br in el.find_all("br"):
        br.replace_with("\n")
    for p in el.find_all(["p", "li", "h1", "h2", "h3", "h4", "h5", "h6", "div", "tr"]):
        p.append("\n")
    return clean(el.get_text())


def original_url(src):
    u = urljoin(BASE, src)
    if "/thumbs/" in u:
        return re.sub(r"_\d+_\d+_\d+(\.\w+)$", r"\1", u.replace("/thumbs/", "/", 1)), u
    if "/imgcrop/" in u:
        return re.sub(r"_\d+_\d+_\d+(\.\w+)$", r"\1", u.replace("/imgcrop/", "/", 1)), u
    return u, u


def top_level_fields(widget):
    out = []
    for f in widget.select(".widget_field"):
        if f.find_parent(class_="mapdata_detail") or f.find_parent(class_="visit_window"):
            continue
        anc = f.find_parent(class_="widget_field")
        if anc is not None:
            continue
        out.append(f)
    return out


def fname_of(f):
    return next((c for c in f.get("class", []) if c != "widget_field"), "")


def parse_detail(soup, url, kind):
    w = soup.select_one(f"div.widget[data-content_type={kind}]")
    rec = OrderedDict()
    rid = soup.select_one("#detail_record_id")
    rec["ID"] = rid["value"] if rid else ""
    rec["Tipo de ficha"] = "Percurso/Rota" if kind == "GeoRouteDetail" else "Ponto de interesse"
    h1 = soup.select_one("h1.pageTitle")
    rec["Nome"] = clean(h1.get_text()) if h1 else ""
    bc = [clean(x.get_text()) for x in soup.select(".breadcrumb li")]
    rec["Secção (breadcrumb)"] = " > ".join(bc[:-1])
    rec["URL"] = url
    md = w.select_one(".mapdata_detail")
    fields = top_level_fields(w)
    extra = OrderedDict()
    images, nested = [], defaultdict(list)
    docs = []
    for f in fields:
        n = fname_of(f)
        if n == "categories_list":
            rec["Categorias"] = "; ".join(clean(x.get_text()) for x in f.select(".label"))
        elif n == "image":
            img = f.find("img")
            if img and img.get("src"):
                orig, thumb = original_url(img["src"])
                images.append({"titulo": img.get("data-title") or f.select_one(".widget_value").get("title", ""),
                               "orig": orig, "thumb": thumb})
        elif n == "text":
            rec["Descrição"] = rich_text(f.select_one(".widget_value"))
            for a in f.select("a[href]"):
                docs.append((clean(a.get_text()), urljoin(BASE, a["href"])))
        elif n == "coordinates":
            la, lo = f.select_one(".latitude"), f.select_one(".longitude")
            if la:
                la.select_one(".widget_label") and la.select_one(".widget_label").decompose()
            if lo:
                lo.select_one(".widget_label") and lo.select_one(".widget_label").decompose()
            rec["Latitude"] = clean(la.get_text()) if la else ""
            rec["Longitude"] = clean(lo.get_text()) if lo else ""
        elif n == "gps":
            a = f.find("a", href=True)
            rec["GPS (KML)"] = urljoin(BASE, a["href"]) if a else ""
        elif n in NESTED:
            for t in f.select(".title, .visit_link .title a"):
                pass
            for li in f.select("li") or []:
                title = li.select_one(".title")
                a = li.select_one("a.wm_link_wrapper, a[href]")
                if title:
                    nested[n].append(f"{clean(title.get_text())} ({urljoin(BASE, a['href']) if a else ''})")
            if not f.select("li"):
                txt = clean(f.get_text(" "))
                if txt:
                    nested[n].append(txt)
        elif n in SKIP_FIELDS:
            continue
        else:
            lab = f.select_one(".widget_label")
            label = clean(lab.get_text()) if lab else {"summary": "Resumo", "brochure_qrcode": "Brochura (QR code)"}.get(n, n)
            val_el = f.select_one(".widget_value") or f
            val = rich_text(val_el)
            links = [a["href"] for a in val_el.select("a[href]") if a["href"].startswith("http")]
            if n == "url" and links:
                val = links[0]
            extra[label] = (extra[label] + " | " + val) if label in extra else val
            for a in val_el.select("a[href]"):
                if FILE_EXT.search(a["href"]):
                    docs.append((clean(a.get_text()), urljoin(BASE, a["href"])))
    if md is not None:
        if not rec.get("Latitude"):
            rec["Latitude"] = md.get("data-map-lat", "")
            rec["Longitude"] = md.get("data-map-long", "")
        rec["Zoom do mapa"] = md.get("data-map-zoom", "")
        if md.get("data-map-kml"):
            rec["KML do mapa"] = urljoin(BASE, md["data-map-kml"])
        summ = md.select_one(".summary")
        rec["Resumo (mapa)"] = rich_text(summ)
    rec.update(extra)
    labels = {"nearby_list": "Pontos próximos", "suggestions": "Sugestões", "related": "Relacionados",
              "articles": "Pontos do percurso", "opinions": "Opiniões", "comments": "Comentários"}
    for k, v in nested.items():
        rec[labels.get(k, k)] = "\n".join(dict.fromkeys(v))
    rec["Documentos/ligações no texto"] = "\n".join(f"{t} — {u}" for t, u in dict.fromkeys(docs))
    return rec, images


def parse_generic(soup, url, ctype):
    h1 = soup.select_one("h1.pageTitle")
    ca = soup.select_one(".central_AREA")
    bc = [clean(x.get_text()) for x in soup.select(".breadcrumb li")]
    txt = ""
    imgs, items = [], []
    if ca:
        c = BeautifulSoup(str(ca), "lxml")
        for x in c.select("script, form, .BO-only, .mapdata_detail, .visit_window"):
            x.decompose()
        txt = rich_text(c)
        for img in ca.select("img[src]"):
            s = img["src"]
            if "/uploads/" in s and "pin_" not in s:
                imgs.append(original_url(s)[0])
        for a in ca.select("a.wm_link_wrapper[href]"):
            t = a.select_one(".title")
            items.append(f"{clean(t.get_text()) if t else ''} ({urljoin(BASE, a['href'])})")
    return {
        "URL": url,
        "Título": clean(h1.get_text()) if h1 else clean(soup.title.get_text()) if soup.title else "",
        "Breadcrumb": " > ".join(bc),
        "Tipo de conteúdo": ctype,
        "Itens listados": "\n".join(dict.fromkeys(items)),
        "Nº itens": len(dict.fromkeys(items)),
        "Imagens": "\n".join(dict.fromkeys(imgs)),
        "Texto": txt[:32000],
    }


def download(job):
    url, fallback, path = job
    if os.path.exists(path) and os.path.getsize(path) > 0:
        return url, path, "ok (cache)"
    for u in (url, fallback):
        if not u:
            continue
        for attempt in range(3):
            try:
                r = S.get(u, timeout=60)
                if r.status_code == 200 and len(r.content) > 0:
                    with open(path, "wb") as fh:
                        fh.write(r.content)
                    return u, path, "ok" if u == url else "ok (miniatura)"
                break
            except requests.RequestException:
                time.sleep(2 * (attempt + 1))
    return url, path, "falhou"


def safe(s):
    s = re.sub(r"[^\w\-]+", "_", unquote(s), flags=re.UNICODE).strip("_")
    return s[:80] or "x"


def main(crawl, out):
    ix = json.load(open(os.path.join(crawl, "index.json"), encoding="utf-8"))
    os.makedirs(os.path.join(out, "fotografias"), exist_ok=True)
    os.makedirs(os.path.join(out, "kml"), exist_ok=True)
    records, record_urls, pages, photos = OrderedDict(), defaultdict(list), [], []
    errors = []
    for r in ix:
        p = os.path.join(crawl, "html", r["file"])
        if r["status"] != 200 or not os.path.exists(p):
            errors.append(r)
            continue
        soup = BeautifulSoup(open(p, encoding="utf-8").read(), "lxml")
        kinds = [w["data-content_type"] for w in soup.select(".central_AREA div.widget[data-content_type]")]
        kind = next((k for k in kinds if k in ("GeoArticleDetail", "GeoRouteDetail")), None)
        pages.append(parse_generic(soup, r["url"], ", ".join(dict.fromkeys(kinds)) or "—"))
        if not kind:
            continue
        warn = soup.select_one(f".central_AREA div.widget[data-content_type={kind}] .widget_warning")
        if warn and not soup.select_one("#detail_record_id"):
            errors.append(dict(r, status="200", ctype="aviso do site: " + clean(warn.get_text())))
            continue
        rec, imgs = parse_detail(soup, r["url"], kind)
        rid = rec["ID"] or r["url"]
        record_urls[rid].append(r["url"])
        if rid in records:
            # preferir o URL "amigável" (com geo_artigo/percurso no caminho)
            if "/pages/" in records[rid][0]["URL"] and "/pages/" not in r["url"]:
                records[rid] = (rec, imgs)
            continue
        records[rid] = (rec, imgs)

    # fotografias
    jobs, photo_rows = [], []
    for rid, (rec, imgs) in records.items():
        for i, im in enumerate(imgs, 1):
            ext = os.path.splitext(urlparse(im["orig"]).path)[1].lower() or ".jpg"
            fn = f"{safe(rid)}_{safe(rec['Nome'])[:50]}_{i:02d}{ext}"
            path = os.path.join(out, "fotografias", fn)
            jobs.append((im["orig"], im["thumb"], path))
            photo_rows.append((rid, rec["Nome"], i, im["titulo"], im["orig"], im["thumb"], fn, path))
    print("fotos a descarregar:", len(jobs), flush=True)
    with ThreadPoolExecutor(max_workers=6) as ex:
        res = list(ex.map(download, jobs))
    # KML dos percursos / pontos
    kjobs = []
    for rid, (rec, _) in records.items():
        k = rec.get("GPS (KML)")
        if k:
            kp = os.path.join(out, "kml", f"{safe(rid)}_{safe(rec['Nome'])[:50]}.kml")
            kjobs.append((k, None, kp))
            rec["Ficheiro KML local"] = "kml/" + os.path.basename(kp)
    with ThreadPoolExecutor(max_workers=6) as ex:
        kres = {j[0]: s for j, (_, _, s) in zip(kjobs, ex.map(download, kjobs))}
    # extrair pontos/extensão do KML dos percursos
    for rid, (rec, _) in records.items():
        kp = rec.get("Ficheiro KML local")
        if kp and os.path.exists(os.path.join(out, kp)):
            raw = open(os.path.join(out, kp), encoding="utf-8", errors="ignore").read()
            coords = re.findall(r"<coordinates>(.*?)</coordinates>", raw, re.S)
            n = sum(len(c.split()) for c in coords)
            rec["Nº pontos no KML"] = n

    # ---------- Excel ----------
    wb = Workbook()
    hdr_font = Font(bold=True, color="FFFFFF")
    hdr_fill = PatternFill("solid", fgColor="1F4E78")
    wrap = Alignment(wrap_text=True, vertical="top")

    def write_sheet(ws, header, rows, widths=None):
        ws.append(header)
        for c in ws[1]:
            c.font, c.fill, c.alignment = hdr_font, hdr_fill, Alignment(wrap_text=True, vertical="center")
        for row in rows:
            ws.append([("" if v is None else (ILLEGAL_CHARACTERS_RE.sub("", str(v))[:32700] if isinstance(v, str) else v)) for v in row])
        ws.freeze_panes = "B2" if ws.title != "Resumo" else None
        ws.auto_filter.ref = ws.dimensions
        for i, h in enumerate(header, 1):
            ws.column_dimensions[get_column_letter(i)].width = (widths or {}).get(h, 22)
        for row in ws.iter_rows(min_row=2):
            for c in row:
                c.alignment = wrap

    # coluna de fotos por ficha
    by_rec = defaultdict(list)
    for (rid, nome, i, tit, orig, thumb, fn, path), (got, _, st) in zip(photo_rows, res):
        by_rec[rid].append((tit, got if st.startswith("ok") else orig, fn, st))
    maxph = max((len(v) for v in by_rec.values()), default=0)

    base_cols = ["Foto principal", "ID", "Tipo de ficha", "Nome", "Secção (breadcrumb)", "Categorias", "Descrição",
                 "Resumo (mapa)", "Morada", "Código Postal", "Localidade", "Concelho", "Telefone", "Telemóvel", "Fax", "Email",
                 "Endereço Web", "Latitude", "Longitude", "Zoom do mapa", "GPS (KML)", "Ficheiro KML local",
                 "Nº pontos no KML"]
    dyn = []
    for rec, _ in records.values():
        for k in rec:
            if k not in base_cols and k not in dyn and k != "URL":
                dyn.append(k)
    cols = base_cols + dyn + ["URL", "Outros URLs da mesma ficha", "Nº fotografias"]
    for i in range(1, maxph + 1):
        cols += [f"Foto {i} — título", f"Foto {i} — URL", f"Foto {i} — ficheiro"]
    ws = wb.active
    ws.title = "Pontos de Interesse"
    rows = []
    for rid, (rec, _) in records.items():
        row = []
        for c in cols:
            if c == "Foto principal":
                row.append("")
            elif c == "Outros URLs da mesma ficha":
                row.append("\n".join(u for u in dict.fromkeys(record_urls[rid]) if u != rec["URL"]))
            elif c == "Nº fotografias":
                row.append(len(by_rec[rid]))
            elif c.startswith("Foto ") and " — " in c:
                n = int(c.split()[1]) - 1
                part = c.split(" — ")[1]
                ph = by_rec[rid][n] if n < len(by_rec[rid]) else None
                row.append("" if not ph else {"título": ph[0], "URL": ph[1], "ficheiro": "fotografias/" + ph[2]}[part])
            elif c == "Concelho":
                m = re.search(r"Concelho:\s*([^\n]+)", rec.get("Morada", "") + "\n" + rec.get("Resumo (mapa)", ""))
                row.append(clean(m.group(1)) if m else "")
            elif c in ("Código Postal", "Localidade"):
                addr = rec.get("Morada", "") or rec.get("Resumo (mapa)", "")
                m = re.search(r"(\d{4}-\d{3})\s*(.*)", addr)
                row.append((m.group(1) if c == "Código Postal" else clean(m.group(2)).split("\n")[0]) if m else "")
            else:
                row.append(rec.get(c, ""))
        rows.append(row)
    keep = [i for i, c in enumerate(cols) if c == "Foto principal" or any(r[i] not in ("", None) for r in rows)]
    cols = [cols[i] for i in keep]
    rows = [[r[i] for i in keep] for r in rows]
    write_sheet(ws, cols, rows, {"Descrição": 70, "Nome": 32, "Foto principal": 24, "URL": 45,
                                 "Secção (breadcrumb)": 34, "Categorias": 30})
    # miniatura incorporada
    os.makedirs(os.path.join(out, ".mini"), exist_ok=True)
    for r_i, rid in enumerate(records.keys(), start=2):
        if not by_rec[rid]:
            continue
        p = os.path.join(out, "fotografias", by_rec[rid][0][2])
        try:
            im = Image.open(p).convert("RGB")
            im.thumbnail((160, 110))
            mp = os.path.join(out, ".mini", f"{r_i}.jpg")
            im.save(mp, quality=80)
            xi = XLImage(mp)
            ws.add_image(xi, f"A{r_i}")
            ws.row_dimensions[r_i].height = 86
        except Exception:
            pass

    ws2 = wb.create_sheet("Fotografias")
    prow = []
    for (rid, nome, i, tit, orig, thumb, fn, path), (got, _, st) in zip(photo_rows, res):
        dims, size = "", ""
        if os.path.exists(path):
            size = round(os.path.getsize(path) / 1024, 1)
            try:
                with Image.open(path) as im:
                    dims = f"{im.size[0]}x{im.size[1]}"
            except Exception:
                pass
        prow.append(["", rid, nome, i, tit, orig, thumb, "fotografias/" + fn, dims, size, st])
    write_sheet(ws2, ["Pré-visualização", "ID ficha", "Nome", "Nº foto", "Título da foto", "URL original",
                      "URL miniatura (site)", "Ficheiro local", "Dimensões (px)", "Tamanho (KB)", "Estado download"],
                prow, {"URL original": 60, "URL miniatura (site)": 60, "Nome": 32, "Ficheiro local": 50,
                       "Pré-visualização": 18})
    for r_i, row in enumerate(prow, start=2):
        p = os.path.join(out, row[7])
        try:
            im = Image.open(p).convert("RGB")
            im.thumbnail((120, 80))
            mp = os.path.join(out, ".mini", f"f{r_i}.jpg")
            im.save(mp, quality=75)
            ws2.add_image(XLImage(mp), f"A{r_i}")
            ws2.row_dimensions[r_i].height = 62
        except Exception:
            pass

    ws3 = wb.create_sheet("Páginas do site")
    ph = ["URL", "Título", "Breadcrumb", "Tipo de conteúdo", "Nº itens", "Itens listados", "Imagens", "Texto"]
    write_sheet(ws3, ph, [[p[h] for h in ph] for p in pages],
                {"URL": 55, "Título": 30, "Breadcrumb": 40, "Itens listados": 60, "Texto": 80, "Imagens": 50})

    # secções (categoria -> fichas)
    ws4 = wb.create_sheet("Secções")
    sec = defaultdict(set)
    for rid, (rec, _) in records.items():
        sec[rec["Secção (breadcrumb)"]].add(rid)
    write_sheet(ws4, ["Secção", "Nº fichas"], sorted([[k, len(v)] for k, v in sec.items()]),
                {"Secção": 70})

    ws5 = wb.create_sheet("Erros e exclusões")
    write_sheet(ws5, ["URL", "Estado HTTP", "Nota"],
                [[e["url"], e["status"], "Página inexistente (404)" if e["status"] == 404 else
                  ("Ligação morta no site — " + e["ctype"]) if str(e["ctype"]).startswith("aviso") else
                  ("Redireciona para site externo (rotadoromanico.com) — fora do âmbito" if "romanico" in e["url"]
                   else "Não-HTML (" + e.get("ctype", "") + ")")] for e in errors] +
                [[k, "", "KML: " + s] for k, s in kres.items() if not s.startswith("ok")],
                {"URL": 70, "Nota": 60})

    ws0 = wb.create_sheet("Resumo", 0)
    ok_ph = sum(1 for _, _, s in res if s.startswith("ok"))
    summary = [
        ["Fonte", BASE + "/turismo"],
        ["Data do crawl", time.strftime("%Y-%m-%d %H:%M UTC", time.gmtime())],
        ["Páginas HTML visitadas", len(pages)],
        ["Fichas únicas (pontos de interesse + percursos)", len(records)],
        ["  — das quais percursos/rotas", sum(1 for r, _ in records.values() if r["Tipo de ficha"] != "Ponto de interesse")],
        ["Fotografias encontradas", len(photo_rows)],
        ["Fotografias descarregadas", ok_ph],
        ["Ficheiros KML descarregados", sum(1 for s in kres.values() if s.startswith("ok"))],
        ["Erros / exclusões", len(errors)],
        ["Nota", "Fotografias em resolução original na pasta 'fotografias'; percursos GPS na pasta 'kml'."],
    ]
    write_sheet(ws0, ["Item", "Valor"], summary, {"Item": 50, "Valor": 90})
    xp = os.path.join(out, "douroetamega_turismo.xlsx")
    wb.save(xp)
    print(json.dumps({r[0]: r[1] for r in summary}, ensure_ascii=False, indent=1))


if __name__ == "__main__":
    main(sys.argv[1], sys.argv[2])
