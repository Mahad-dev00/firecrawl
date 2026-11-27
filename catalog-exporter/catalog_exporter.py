#!/usr/bin/env python3
"""Conservative product catalog crawler and structured Excel exporter."""
from __future__ import annotations
import argparse, hashlib, itertools, json, re, sys, time
from collections import deque
from datetime import datetime, timezone
from urllib.parse import urljoin, urlparse, urldefrag
import requests
from bs4 import BeautifulSoup
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Border, Side, Alignment
from openpyxl.worksheet.table import Table, TableStyleInfo

DEFAULT_SITE = "https://eu.chodniki.com/"
USER_AGENT = "CatalogResearchBot/1.0 (catalog export; respectful crawl)"
SKIP_PATH_PARTS = ("/cart", "/checkout", "/login", "/my-account", "/account", "/search", "/contact", "/wishlist", "/compare", "/order", "/module/")
MAX_OPTION_COMBINATIONS = 200
REQUEST_DELAY = 0.4

def clean(value):
    if value is None: return ""
    if isinstance(value, (dict, list)): return json.dumps(value, ensure_ascii=False)
    return re.sub(r"\s+", " ", str(value)).strip()

def stable_id(prefix, url):
    return f"{prefix}-{hashlib.sha1(url.encode('utf-8')).hexdigest()[:12].upper()}"

def same_host(url, base):
    return urlparse(url).netloc.lower() == urlparse(base).netloc.lower()

def normalize_url(url):
    url, _ = urldefrag(url)
    parsed = urlparse(url)
    return parsed._replace(query="", fragment="").geturl().rstrip("/")

def parse_price(value):
    if value is None: return ""
    text = clean(value).replace("\u00a0", " ")
    match = re.search(r"[-+]?\d[\d\s.,]*", text)
    if not match: return text
    raw = match.group(0).strip().replace(" ", "")
    if "," in raw and "." in raw:
        raw = raw.replace(",", "") if raw.rfind(".") > raw.rfind(",") else raw.replace(".", "").replace(",", ".")
    elif "," in raw: raw = raw.replace(",", ".")
    try: return float(raw)
    except ValueError: return text

def jsonld_objects(soup):
    out=[]
    for script in soup.select('script[type="application/ld+json"]'):
        try: data=json.loads(script.string or script.get_text())
        except Exception: continue
        def walk(obj):
            if isinstance(obj, dict):
                if "@graph" in obj: walk(obj["@graph"])
                out.append(obj)
            elif isinstance(obj, list):
                for x in obj: walk(x)
        walk(data)
    return out

def is_product_page(soup, url, ld):
    if any(str(x.get("@type", "")).lower() in ("product", "productgroup") for x in ld): return True
    if soup.select_one('[itemtype*="schema.org/Product"], .product-detail, #product, .product-information, .product-prices'): return True
    if soup.select_one('meta[property="product:price:amount"], meta[itemprop="price"], [itemprop="sku"]'): return True
    # Fallback signals common to shop product pages: price plus add-to-cart or product reference.
    has_price = bool(soup.select_one(".price, .product-price, .current-price, [itemprop=price], meta[property='product:price:amount']"))
    has_cart = bool(soup.select_one("button.add-to-cart, .add-to-cart, [data-button-action='add-to-cart'], form[action*='cart']"))
    has_ref = bool(soup.select_one(".product-reference, [itemprop=sku], [data-product-reference]"))
    return has_price and (has_cart or has_ref)

def extract_meta(soup, selectors):
    for selector, attr in selectors:
        node=soup.select_one(selector)
        if node:
            val=node.get(attr) if attr else node.get_text(" ", strip=True)
            if val: return clean(val)
    return ""

def extract_images(soup, page_url):
    result=[]; seen=set()
    selectors=[".product-cover img", ".product-images img", ".images-container img", ".product-image img", "[itemprop=image]", "meta[property='og:image']"]
    for selector in selectors:
        for node in soup.select(selector):
            src=node.get("content") or node.get("data-src") or node.get("data-lazy-src") or node.get("src")
            if not src and node.get("srcset"): src=node.get("srcset").split(",")[0].strip().split(" ")[0]
            if src:
                full=urljoin(page_url,src)
                if full.startswith(("http://","https://")) and full not in seen: seen.add(full); result.append(full)
    for a in soup.select(".product-images a, .thumb a, .images-container a"):
        href=a.get("href")
        if href:
            full=urljoin(page_url,href)
            if full.startswith(("http://","https://")) and full not in seen: seen.add(full); result.append(full)
    return result

def extract_attributes(soup):
    result=[]; seen=set()
    for row in soup.select(".product-features tr, .data-sheet tr, table tr, .product-features li, .product-features .feature"):
        cells=row.find_all(["th","td"],recursive=False)
        if len(cells)>=2: name,value=clean(cells[0].get_text(" ",strip=True)),clean(cells[1].get_text(" ",strip=True))
        else:
            n=row.select_one(".name, .feature-name, dt"); v=row.select_one(".value, .feature-value, dd")
            name=clean(n.get_text(" ",strip=True)) if n else ""; value=clean(v.get_text(" ",strip=True)) if v else ""
        if name and value and name.lower() not in ("description","price") and (name,value) not in seen: seen.add((name,value)); result.append((name.rstrip(": "),value))
    for node in soup.select('[itemprop="additionalProperty"]'):
        n=node.select_one('[itemprop="name"]'); v=node.select_one('[itemprop="value"]')
        if n and v:
            pair=(clean(n.get_text(" ",strip=True)),clean(v.get_text(" ",strip=True)))
            if pair not in seen: seen.add(pair); result.append(pair)
    return result

def extract_option_groups(soup):
    groups=[]
    for select in soup.select("select"):
        sid=select.get("id"); label=""
        if sid:
            lab=soup.select_one(f'label[for="{sid}"]'); label=clean(lab.get_text(" ",strip=True)) if lab else ""
        label=label or clean(select.get("name") or select.get("aria-label") or sid or "Option")
        vals=[]
        for opt in select.find_all("option"):
            value=clean(opt.get("value")); text=clean(opt.get_text(" ",strip=True))
            if value and text and not opt.has_attr("disabled") and not re.search(r"(choose|select|please)",text,re.I): vals.append({"value":value,"label":text,"price":opt.get("data-price") or ""})
        if vals: groups.append({"name":label,"values":vals})
    for group in soup.select(".product-variants fieldset, .product-variants .input-container, [data-product-attribute]"):
        lab=group.select_one("label, legend"); label=clean(lab.get_text(" ",strip=True)) if lab else clean(group.get("data-product-attribute") or "Option")
        vals=[]
        for node in group.select("input, button, [data-value]"):
            value=clean(node.get("value") or node.get("data-value")); text=clean(node.get("title") or node.get("aria-label") or node.get_text(" ",strip=True) or value)
            if value and text: vals.append({"value":value,"label":text,"price":node.get("data-price") or ""})
        if vals: groups.append({"name":label,"values":vals})
    unique=[]; keys=set()
    for g in groups:
        key=(g["name"],tuple(v["value"] for v in g["values"]))
        if key not in keys: keys.add(key); unique.append(g)
    return unique

def walk_sitemaps(session, base, delay):
    seeds=[urljoin(base,x) for x in ("sitemap.xml","sitemap_index.xml","1_index_sitemap.xml","sitemap-index.xml")]
    try:
        r=session.get(urljoin(base,"robots.txt"),timeout=20)
        if r.ok: seeds += [line.split(":",1)[1].strip() for line in r.text.splitlines() if line.lower().startswith("sitemap:")]
    except requests.RequestException: pass
    queue=deque(dict.fromkeys(seeds)); seen=set(); urls=[]
    while queue and len(seen)<80:
        sm=queue.popleft()
        if sm in seen or not same_host(sm,base): continue
        seen.add(sm)
        try:
            time.sleep(delay); response=session.get(sm,timeout=25)
            if not response.ok: continue
            xml=BeautifulSoup(response.text,"xml")
            for loc in xml.find_all("loc"):
                locurl=clean(loc.get_text())
                if not locurl: continue
                if locurl.lower().endswith(".xml") or "sitemap" in locurl.lower():
                    if same_host(locurl,base): queue.append(locurl)
                elif same_host(locurl,base): urls.append(normalize_url(locurl))
        except requests.RequestException: continue
    return list(dict.fromkeys(urls))

def parse_product(soup,url,ld):
    canonical=soup.select_one('link[rel="canonical"]')
    product_url=normalize_url(urljoin(url,canonical.get("href"))) if canonical and canonical.get("href") else normalize_url(url)
    p_id=stable_id("P",product_url)
    title=extract_meta(soup,[("h1",None),("meta[property='og:title']","content"),("meta[name='title']","content"),("title",None)])
    sku=extract_meta(soup,[("[itemprop='sku']",None),("meta[itemprop='sku']","content"),("meta[property='product:retailer_item_id']","content"),(".product-reference span",None),(".product-reference",None),("[data-product-reference]","data-product-reference")])
    brand=extract_meta(soup,[("[itemprop='brand']",None),("meta[property='product:brand']","content"),(".product-manufacturer",None),(".manufacturer",None)])
    description=extract_meta(soup,[("#description",None),(".product-description",None),("[itemprop='description']",None),("meta[name='description']","content")])
    short_desc=extract_meta(soup,[(".product-description-short",None),("meta[name='description']","content")])
    breadcrumb=[]
    for n in soup.select(".breadcrumb li, .breadcrumb a, nav[aria-label*=breadcrumb] a"):
        t=clean(n.get_text(" ",strip=True))
        if t and t.lower() not in ("home","inicio","start"): breadcrumb.append(t)
    category_path=" > ".join(dict.fromkeys(breadcrumb))
    price=extract_meta(soup,[("meta[property='product:price:amount']","content"),("meta[itemprop='price']","content"),("[itemprop='price']","content"),(".current-price span",None),(".current-price",None),(".product-price",None)])
    currency=extract_meta(soup,[("meta[property='product:price:currency']","content"),("[itemprop='priceCurrency']","content")])
    stock=extract_meta(soup,[("[itemprop='availability']","href"),(".product-availability",None),(".availability",None),("#product-availability",None)])
    manufacturer=extract_meta(soup,[(".product-manufacturer",None),("[itemprop='manufacturer']",None)])
    images=extract_images(soup,url); attributes=extract_attributes(soup); options=extract_option_groups(soup)
    pd=next((x for x in ld if str(x.get("@type","")).lower() in ("product","productgroup")),{})
    if isinstance(pd,dict):
        title=title or clean(pd.get("name")); sku=sku or clean(pd.get("sku")); description=description or clean(pd.get("description"))
        b=pd.get("brand"); brand=brand or clean(b.get("name") if isinstance(b,dict) else b)
        img=pd.get("image")
        for image in (img if isinstance(img,list) else [img] if img else []):
            full=urljoin(url,image if isinstance(image,str) else image.get("url","") if isinstance(image,dict) else "")
            if full and full not in images: images.append(full)
        offers=pd.get("offers",{}); offers=offers[0] if isinstance(offers,list) and offers else offers
        if isinstance(offers,dict):
            price=price or offers.get("price") or offers.get("lowPrice") or ""; currency=currency or offers.get("priceCurrency",""); stock=stock or offers.get("availability","")
    return {"product_id":p_id,"name":title,"sku":sku,"brand":brand,"manufacturer":manufacturer,"description":description,"short_description":short_desc,"category_path":category_path,"price":parse_price(price),"currency":currency,"stock_status":stock,"source_url":product_url,"images":images,"attributes":attributes,"option_groups":options,"jsonld":pd}

def variants_from_jsonld(p):
    ld=p.get("jsonld") or {}; raw=ld.get("hasVariant") or ld.get("variants") or []
    if isinstance(raw,dict): raw=[raw]
    out=[]
    for v in raw:
        if not isinstance(v,dict): continue
        attrs={}
        props=v.get("additionalProperty",[])
        if isinstance(props,list):
            for prop in props:
                if isinstance(prop,dict) and prop.get("name"): attrs[clean(prop["name"])]=clean(prop.get("value"))
        offers=v.get("offers",{}); offers=offers[0] if isinstance(offers,list) and offers else offers
        if not isinstance(offers,dict): offers={}
        out.append({"parent_id":p["product_id"],"variation_id":stable_id("V",p["source_url"]+clean(v.get("sku"))+clean(v.get("name"))),"sku":clean(v.get("sku")),"name":clean(v.get("name")),"price":parse_price(offers.get("price")),"currency":clean(offers.get("priceCurrency") or p["currency"]),"stock":clean(offers.get("availability")),"attributes":attrs,"source":"structured-data","confidence":"explicit"})
    return out

def make_variants(p):
    explicit=variants_from_jsonld(p)
    if explicit: return explicit
    groups=p["option_groups"]
    if not groups:
        return [{"parent_id":p["product_id"],"variation_id":stable_id("V",p["source_url"]+"|default"),"sku":p["sku"],"name":p["name"],"price":p["price"],"currency":p["currency"],"stock":p["stock_status"],"attributes":{},"source":"single-product","confidence":"single"}]
    total=1
    for g in groups: total*=len(g["values"])
    if total>MAX_OPTION_COMBINATIONS:
        return [{"parent_id":p["product_id"],"variation_id":stable_id("V",p["source_url"]+"|options-review"),"sku":"","name":p["name"],"price":"","currency":p["currency"],"stock":"","attributes":{"Options":"; ".join(g["name"]+": "+", ".join(v["label"] for v in g["values"]) for g in groups)},"source":"options-review","confidence":"review"}]
    out=[]
    for combo in itertools.product(*(g["values"] for g in groups)):
        attrs={groups[i]["name"]:combo[i]["label"] for i in range(len(groups))}
        key="|".join(groups[i]["name"]+":"+combo[i]["value"] for i in range(len(groups)))
        out.append({"parent_id":p["product_id"],"variation_id":stable_id("V",p["source_url"]+"|"+key),"sku":"","name":p["name"]+" — "+" / ".join(attrs.values()),"price":"","currency":p["currency"],"stock":"","attributes":attrs,"source":"option-values","confidence":"review-inferred"})
    return out

def skip_url(url,base):
    path=urlparse(url).path.lower()
    return not same_host(url,base) or any(x in path for x in SKIP_PATH_PARTS) or path.endswith((".jpg",".jpeg",".png",".webp",".pdf",".zip"))

def links_from(soup,current,base):
    links=[]
    for a in soup.find_all("a",href=True):
        u=normalize_url(urljoin(current,a["href"]))
        if u.startswith(("http://","https://")) and not skip_url(u,base): links.append(u)
    return links

def crawl(base,mode,max_products,max_pages,delay):
    base=normalize_url(base); session=requests.Session(); session.headers.update({"User-Agent":USER_AGENT,"Accept":"text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8"})
    sitemap=walk_sitemaps(session,base,delay); queue=deque(sitemap or [base]); visited=set(); products=[]; categories=set(); errors=[]
    while queue and len(visited)<max_pages and (mode!="sample" or len(products)<max_products):
        url=queue.popleft()
        if url in visited or skip_url(url,base): continue
        visited.add(url)
        try:
            time.sleep(delay); resp=session.get(url,timeout=30); resp.raise_for_status()
            soup=BeautifulSoup(resp.text,"lxml"); ld=jsonld_objects(soup)
            if is_product_page(soup,url,ld):
                p=parse_product(soup,url,ld)
                if p["name"]: products.append(p); continue
            page_title=extract_meta(soup,[("h1",None),("title",None)])
            if page_title: categories.add((page_title,url))
            for link in links_from(soup,url,base):
                if link not in visited and link not in queue: queue.append(link)
        except Exception as e: errors.append((url,clean(str(e))[:250]))
    return products,sorted(categories),errors,len(visited),len(sitemap)

def workbook_export(products,categories,errors,pages,sitemap_count,output,site,mode,max_pages):
    wb=Workbook(); wsP=wb.active; wsP.title="Products"; wsV=wb.create_sheet("Variations"); wsI=wb.create_sheet("Images"); wsA=wb.create_sheet("Attributes"); wsC=wb.create_sheet("Categories"); wsW=wb.create_sheet("WooCommerce"); wsQ=wb.create_sheet("Quality Control"); wsS=wb.create_sheet("Run Summary")
    headers={wsP:["Product ID","Product name","Parent SKU / reference","Brand","Manufacturer","Category path","Short description","Full description","Base price","Currency","Stock status","Main image URL","Source product URL","Image count","Variation count","Product type"],wsV:["Variation ID","Parent product ID","Parent product name","Variation SKU / reference","Variation name","Price","Currency","Stock status","Attributes","Extraction source","Confidence / review status","Source product URL"],wsI:["Image ID","Parent product ID","Variation ID","Product name","Image URL","Image order","Is main image","Source product URL"],wsA:["Product ID","Variation ID","Product name","Attribute name","Attribute value","Source URL"],wsC:["Category ID","Category name","Category URL","Discovery source"],wsW:["Type","SKU","Name","Parent SKU","Published","Regular price","Sale price","Categories","Short description","Description","Images","Stock status","Attribute 1 name","Attribute 1 value(s)","Attribute 1 visible","Attribute 1 global","Attribute 2 name","Attribute 2 value(s)","Attribute 2 visible","Attribute 2 global","Source URL","Internal product ID","Review status"],wsQ:["Severity","Issue","Product ID","Product name","SKU","Source URL","Details"]}
    for ws,h in headers.items(): ws.append(h)
    for name,url in categories: wsC.append([stable_id("C",url),name,url,"Discovered during crawl"])
    for p in products:
        vs=make_variants(p); p["variants"]=vs; variable=bool(p["option_groups"] or len(vs)>1)
        wsP.append([p["product_id"],p["name"],p["sku"],p["brand"],p["manufacturer"],p["category_path"],p["short_description"],p["description"],p["price"],p["currency"],p["stock_status"],p["images"][0] if p["images"] else "",p["source_url"],len(p["images"]),len(vs),"variable" if variable else "simple"])
        for severity,issue,missing in [("HIGH","Missing source SKU/reference",not p["sku"]),("HIGH","Missing price",not p["price"]),("MEDIUM","Missing product images",not p["images"]),("MEDIUM","Missing description",not p["description"])]:
            if missing: wsQ.append([severity,issue,p["product_id"],p["name"],p["sku"],p["source_url"],"Not detected in source page"])
        if p["option_groups"] and not variants_from_jsonld(p): wsQ.append(["REVIEW","Variation options need verification",p["product_id"],p["name"],p["sku"],p["source_url"],"Option values found but explicit variant SKU/price combinations were not exposed. Variation rows are inferred and need review."])
        skus=set()
        for v in vs:
            wsV.append([v["variation_id"],v["parent_id"],p["name"],v["sku"],v["name"],v["price"],v["currency"],v["stock"],json.dumps(v["attributes"],ensure_ascii=False),v["source"],v["confidence"],p["source_url"]])
            if v["sku"] and v["sku"] in skus: wsQ.append(["HIGH","Duplicate SKU within product",p["product_id"],p["name"],v["sku"],p["source_url"],"Duplicate variation SKU"])
            if v["sku"]: skus.add(v["sku"])
            if v["confidence"] in ("review","review-inferred"): wsQ.append(["REVIEW","Unverified/inferred variation",p["product_id"],p["name"],v["sku"],p["source_url"],"Generated from option values; SKU, combination and price are not verified."])
            for key,val in v["attributes"].items(): wsA.append([p["product_id"],v["variation_id"],p["name"],key,val,p["source_url"]])
        for key,val in p["attributes"]: wsA.append([p["product_id"],"",p["name"],key,val,p["source_url"]])
        for i,img in enumerate(p["images"],1): wsI.append([stable_id("I",p["source_url"]+img),p["product_id"],"",p["name"],img,i,i==1,p["source_url"]])
        category=p["category_path"].replace(" > ",", "); image_list=", ".join(p["images"]); attrs={g["name"]:", ".join(x["label"] for x in g["values"]) for g in p["option_groups"]}
        def wcrow(typ,sku,name,parent,price,at,review):
            pair=list(at.items())[:2]; pair += [("","")]*(2-len(pair))
            return [typ,sku,name,parent,1,price,"",category,p["short_description"],p["description"],image_list,"",pair[0][0],pair[0][1],1,0,pair[1][0],pair[1][1],1,0,p["source_url"],p["product_id"],review]
        if variable:
            wsW.append(wcrow("variable",p["sku"],p["name"],"","",attrs,"Review variation mapping"))
            for v in vs:
                if v["confidence"]=="explicit": wsW.append(wcrow("variation",v["sku"],v["name"],p["sku"],v["price"],v["attributes"],""))
                # Do not export inferred combinations as WooCommerce child rows; they lack confirmed SKUs and prices.
        else: wsW.append(wcrow("simple",p["sku"],p["name"],"",p["price"],{},""))
    # Flag source identifiers reused across distinct products (including explicit variants).
    sku_owners={}
    for product in products:
        identifiers=[product.get("sku","")]+[v.get("sku","") for v in product.get("variants",[]) if v.get("confidence")=="explicit"]
        for identifier in identifiers:
            identifier=clean(identifier)
            if not identifier: continue
            owner=sku_owners.get(identifier)
            if owner and owner["product_id"]!=product["product_id"]:
                wsQ.append(["HIGH","SKU reused across products",product["product_id"],product["name"],identifier,product["source_url"],"Also appears on "+owner["name"]+" ("+owner["source_url"]+")"])
            else: sku_owners[identifier]={"product_id":product["product_id"],"name":product["name"],"source_url":product["source_url"]}
    for url,msg in errors: wsQ.append(["MEDIUM","Page fetch failed","","","","",url+" — "+msg])
    if not products: wsQ.append(["HIGH","No products extracted","","","","","No product pages recognized. Inspect the site-specific discovery rules."])
    summary=[["Catalog export report","Value"],["Site",site],["Mode",mode],["Run timestamp (UTC)",datetime.now(timezone.utc).isoformat()],["Pages visited",pages],["Sitemap URLs discovered",sitemap_count],["Products extracted",len(products)],["Variation records",sum(len(p["variants"]) for p in products)],["Category/navigation pages",len(categories)],["Fetch errors",len(errors)],["Maximum page limit",max_pages],["Important","Review Quality Control and verify inferred variations before import."]]
    for row in summary: wsS.append(row)
    header_fill=PatternFill("solid",fgColor="17365D"); header_font=Font(color="FFFFFF",bold=True); border=Border(bottom=Side(style="thin",color="D9EAF7"))
    for ws in wb.worksheets:
        ws.freeze_panes="A2"; ws.sheet_view.showGridLines=False; ws.auto_filter.ref=ws.dimensions
        for cell in ws[1]: cell.fill=header_fill; cell.font=header_font; cell.alignment=Alignment(horizontal="center",vertical="center",wrap_text=True); cell.border=border
        ws.row_dimensions[1].height=32
        for col in ws.columns:
            letter=col[0].column_letter; widths=[len(str(c.value or "")) for c in col[:100]]; ws.column_dimensions[letter].width=max(12,min(48,max(widths or [12])+2))
        for row in ws.iter_rows(min_row=2):
            for cell in row: cell.alignment=Alignment(vertical="top",wrap_text=cell.column in (6,7,8,9,10,11,12,13,14,15,16,17,18,19,20,21,22,23))
    for ws in (wsV,wsW,wsQ):
        for row in ws.iter_rows(min_row=2):
            for cell in row:
                if isinstance(cell.value,str) and ("review" in cell.value.lower() or "inferred" in cell.value.lower()): cell.fill=PatternFill("solid",fgColor="FFF2CC"); cell.font=Font(color="9C6500")
    for ws in wb.worksheets:
        if ws.max_row>1 and ws.max_column:
            table=Table(displayName="Tbl"+re.sub(r"[^A-Za-z0-9]","",ws.title),ref=f"A1:{ws.cell(ws.max_row,ws.max_column).coordinate}")
            table.tableStyleInfo=TableStyleInfo(name="TableStyleMedium2",showRowStripes=True,showColumnStripes=False,showFirstColumn=False,showLastColumn=False); ws.add_table(table)
    wb.save(output)

def main():
    ap=argparse.ArgumentParser(); ap.add_argument("--site",default=DEFAULT_SITE); ap.add_argument("--mode",choices=["sample","full"],default="sample"); ap.add_argument("--max-products",type=int,default=20); ap.add_argument("--max-pages",type=int,default=10000); ap.add_argument("--delay",type=float,default=REQUEST_DELAY); ap.add_argument("--output",default="chodniki-catalog.xlsx"); args=ap.parse_args()
    if args.max_pages<1 or args.max_products<1: ap.error("limits must be positive")
    print(f"Starting {args.mode} crawl for {args.site}",flush=True)
    ps,cats,errs,visited,sitemap_count=crawl(args.site,args.mode,args.max_products,args.max_pages,args.delay)
    workbook_export(ps,cats,errs,visited,sitemap_count,args.output,args.site,args.mode,args.max_pages)
    print(f"Done. Pages={visited}; sitemap URLs={sitemap_count}; products={len(ps)}; errors={len(errs)}; output={args.output}",flush=True)
    return 0 if ps else 2
if __name__=="__main__": sys.exit(main())
