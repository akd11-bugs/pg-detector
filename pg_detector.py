"""
PG Detector: find small Indian D2C sites that use Razorpay.

Stage 1 (static, ~1s/site): fetch the homepage and one product page, then grep for SDK fingerprints.
Stage 2 (headless, ~15s/site, run only when stage 1 is inconclusive): open a product page,
         click Buy Now / Add to Cart, go to checkout, and log every network call to a known PG domain.
         It stops BEFORE typing a phone number, OTP or address. No fake orders and no OTP spam.

It obeys robots.txt and waits 1s (or the site's Crawl-delay) between requests to the same site.
Results are saved as each domain finishes; rerun the same command to resume after a crash.
Outputs: results.xlsx (Summary, Leads, Rejected), results.csv, results_rejected.csv, results.jsonl.

Usage:
    pip install -r requirements.txt && playwright install chromium
    python pg_detector.py domains.txt results.csv
    python -m pytest test_pg_detector.py
"""
import argparse, asyncio, csv, json, os, re, sys
from datetime import datetime, timezone
from urllib.parse import urljoin
from urllib.robotparser import RobotFileParser
import httpx
from playwright.async_api import async_playwright
from excel_report import write_xlsx

# Each label maps to regexes matched against HTML or network-request URLs.
SIGNATURES = {
    # Strong = Razorpay code is actually loaded or configured on the site (script, live key, network call,
    # or the Razorpay option listed in Shopify's payment step). Weak = the word only appears in page text.
    "razorpay":          [r"checkout\.razorpay\.com", r"api\.razorpay\.com", r"cdn\.razorpay\.com",
                          r"rzp_live_[A-Za-z0-9]{6,}", r"Razorpay Secure", r"razorpay-payment-button", r"RazorpaySdk"],
    "razorpay_magic":    [r"magic-checkout", r"razorpay.{0,40}magic", r"magic.{0,40}razorpay"],
    "razorpay_weak":     [r"razorpay"],
    # Checkout layers: they load the gateway only after a phone number is entered, so Razorpay stays hidden
    "gokwik":            [r"gokwik\.co"],
    "shiprocket_fastrr": [r"fastrr", r"pickrr\.com"],
    "simpl":             [r"getsimpl\.com", r"simpl-checkout"],
}
CHECKOUT_LAYERS = {"gokwik", "shiprocket_fastrr", "simpl"}
MEANING = {"RAZORPAY": "Razorpay code is loaded or configured on the site",
           "RAZORPAY_WEAK": "Razorpay mentioned but no Razorpay code found: needs a judgment check",
           "UNKNOWN_CHECKOUT_LAYER": "Checkout runs through a layer that hides the gateway: check by hand",
           "NOT_RAZORPAY": "No Razorpay found"}
ORDER = {"RAZORPAY": 0, "RAZORPAY_WEAK": 1, "UNKNOWN_CHECKOUT_LAYER": 2}  # also the set of lead verdicts

def verdict(ev):
    if {"razorpay", "razorpay_magic"} & set(ev): return "RAZORPAY"
    if "razorpay_weak" in ev: return "RAZORPAY_WEAK"
    if CHECKOUT_LAYERS & set(ev): return "UNKNOWN_CHECKOUT_LAYER"
    return "NOT_RAZORPAY"
PLATFORM = {"shopify": r"cdn\.shopify\.com|Shopify\.theme", "woocommerce": r"woocommerce",
            "magento": r"Magento|(?<![a-z])mage/", "wix": r"wixstatic"}  # no match = "unknown", usually custom-built
# Target is standalone (custom-built) sites, so these hosted-store platforms are rejected before any other check
EXCLUDED_PLATFORMS = {"shopify", "woocommerce"}
UA = {"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 Chrome/124 Safari/537.36"}

# ---------- ICP qualification: small, India-only, fashion D2C / ecommerce / SaaS ----------
# Known large players to exclude outright. Extend it, or load the Tranco top-10k list and exclude anything on it.
BIG_BRANDS = {"zomato.com", "swiggy.com", "myntra.com", "nykaa.com", "flipkart.com", "ajio.com", "meesho.com",
              "tatacliq.com", "lenskart.com", "mamaearth.in", "boat-lifestyle.com", "bewakoof.com", "snitch.co.in",
              "thesouledstore.com", "firstcry.com", "zepto.com", "blinkit.com", "bigbasket.com", "freshworks.com",
              "zoho.com", "chargebee.com", "razorpay.com", "cred.club", "urbancompany.com", "pepperfry.com"}

INDIA_SIGNALS = [r"₹|Rs\.?\s?\d|INR", r"\+91[\s-]?\d", r"\b\d{2}[A-Z]{5}\d{4}[A-Z]\dZ[A-Z\d]\b",  # GSTIN
                 r"\b[1-9]\d{5}\b.{0,40}India|India.{0,40}\b[1-9]\d{5}\b", r"ships? (only )?(within|across) India",
                 r"Cash on Delivery|\bCOD\b", r"pan[- ]India"]
GLOBAL_SIGNALS = [r"currency[-_ ]selector|country[-_ ]selector", r"\bUSD\b|\$\d|€\d|£\d|AED\s?\d",
                  r"(we )?ship(ping)? (worldwide|internationally|to \d+ countries)", r"international shipping",
                  r"\b(US|UK|UAE|Singapore) office\b"]
CATEGORY = {
    "fashion_d2c": r"kurta|saree|kurti|lehenga|ethnic wear|apparel|t-?shirts?|dresses|co-?ord|streetwear|footwear|jewell?ery",
    "ecommerce":   r"add to cart|shop now|free shipping|collections/",
    "saas":        r"free trial|per (user|month)|/mo\b|book a demo|pricing|api docs|sign up free|dashboard",
}

def qualify(domain, html, product_count=None):
    """Return (passes, category, reasons)."""
    reasons = []
    if any(domain == b or domain.endswith("." + b) for b in BIG_BRANDS):
        return False, "", ["big_brand_blocklist"]
    india = sum(bool(re.search(p, html, re.I)) for p in INDIA_SIGNALS)
    global_ = sum(bool(re.search(p, html, re.I)) for p in GLOBAL_SIGNALS)
    if domain.endswith(".in") or domain.endswith(".co.in"):
        india += 1
    # Store currency set to INR (Shopify / schema.org) is decisive on its own, even for .com stores
    if re.search(r'"(active|currencyCode|priceCurrency)"\s*:\s*"INR"', html):
        india += 2
    if india < 2: reasons.append(f"weak_india_signal({india})")
    if global_ >= 2: reasons.append(f"sells_internationally({global_})")
    # Size proxies: a huge catalogue or app-store presence usually means a scaled brand
    if product_count and product_count >= 1000: reasons.append(f"large_catalog({product_count})")
    if re.search(r"play\.google\.com/store/apps|apps\.apple\.com", html): reasons.append("has_mobile_app")
    cat = next((c for c, p in CATEGORY.items() if re.search(p, html, re.I)), "other")
    if cat == "other": reasons.append("category_unclear")
    hard_fail = any(r.startswith(("sells_internationally", "large_catalog", "weak_india")) for r in reasons)
    return not hard_fail, cat, reasons

# ---------- Polite fetching: robots.txt, a delay between requests to a site, and retries ----------
POLITE_DELAY = 1.0   # seconds before each request to a site, unless its robots.txt sets a Crawl-delay
RETRY_BACKOFF = 1.0  # seconds, doubled on each retry
ROBOTS = {}          # domain -> RobotFileParser, loaded once per domain in scan_one

class RobotsDisallowed(Exception):
    pass

async def load_robots(client, domain):
    rp = RobotFileParser()
    try:
        r = await client.get(f"https://{domain}/robots.txt", follow_redirects=True, timeout=10)
        rp.parse(r.text.splitlines() if r.status_code == 200 else [])
    except httpx.HTTPError:
        rp.parse([])  # no robots.txt reachable: everything is allowed
    ROBOTS[domain] = rp

def allowed(url):
    rp = ROBOTS.get(clean(url))
    return rp is None or rp.can_fetch("*", url)

async def get(client, url, **kw):
    """GET that obeys robots.txt, waits between requests, and retries network errors, 429 and 5xx."""
    if not allowed(url):
        raise RobotsDisallowed(url)
    rp = ROBOTS.get(clean(url))
    for attempt in range(3):
        await asyncio.sleep((rp and rp.crawl_delay("*")) or POLITE_DELAY)
        try:
            r = await client.get(url, **kw)
            if r.status_code not in (429, 500, 502, 503, 504) or attempt == 2:
                return r
        except httpx.TransportError:
            if attempt == 2:
                raise
        await asyncio.sleep(RETRY_BACKOFF * 2 ** attempt)

async def shopify_products(client, url):
    """Return (product count, first product handle). Pages /products.json up to 1,000 products."""
    n, handle = 0, None
    for page in range(1, 5):
        try:
            batch = (await get(client, f"{url}/products.json?limit=250&page={page}", timeout=10)).json()["products"]
        except Exception:
            break
        handle = handle or (batch[0]["handle"] if batch else None)
        n += len(batch)
        if len(batch) < 250: break
    return n or await sitemap_product_count(client, url), handle

async def sitemap_product_count(client, url):
    """Fallback when products.json is blocked: count <url> entries in Shopify's product sitemaps."""
    try:
        index = (await get(client, f"{url}/sitemap.xml", timeout=10)).text
        n = 0
        for sm in re.findall(r"<loc>([^<]*sitemap_products[^<]*)</loc>", index)[:4]:
            n += (await get(client, sm.replace("&amp;", "&"), timeout=15)).text.count("<url>")
            if n >= 1000: break
        return n or None  # None: size unknown, not small
    except Exception:
        return None

def match(text):
    return sorted({k for k, pats in SIGNATURES.items() if any(re.search(p, text, re.I) for p in pats)})

def platform_of(html):
    return next((k for k, p in PLATFORM.items() if re.search(p, html, re.I)), "unknown")

def evidence(text, source, ev):
    """Record which signal matched, where, and a short snippet, so an agent can check the reasoning."""
    for sig, pats in SIGNATURES.items():
        if sig in ev:
            continue
        for p in pats:
            m = re.search(p, text, re.I)
            if m:
                s = max(0, m.start() - 60)
                ev[sig] = {"source": source, "pattern": p, "snippet": text[s:m.end() + 60].replace("\n", " ")}
                break

async def static_scan(client, domain, ev):
    url = f"https://{domain}"
    resp = await get(client, url, timeout=15)
    resp.raise_for_status()  # 403/503 bot walls become UNREACHABLE, not DISQUALIFIED
    html = resp.text
    evidence(html, url, ev)
    pdp, plat = None, platform_of(html)
    if plat in EXCLUDED_PLATFORMS:
        return plat, False, pdp, "", [f"platform_excluded({plat})"], None, html
    shopify = "cdn.shopify.com" in html
    count, handle = await shopify_products(client, url) if shopify else (None, None)
    passes, cat, reasons = qualify(domain, html, count)
    if shopify and count is None:
        reasons.append("catalog_size_unknown")  # products.json is blocked, so the size check could not run
    if not passes:
        return plat, False, pdp, cat, reasons, count, html
    if handle:  # Shopify: scan a real product page
        pdp = f"{url}/products/{handle}"
        try:
            evidence((await get(client, pdp, timeout=15)).text, pdp, ev)
        except Exception:
            pass
    if cat == "saas":  # SaaS has no cart: Razorpay usually loads on the pricing or billing page
        for path in ("/pricing", "/plans", "/billing"):
            try:
                evidence((await get(client, url + path, timeout=10)).text, url + path, ev)
            except Exception:
                pass
    return plat, True, pdp, cat, reasons, count, html

# ---------- Contacts: the business email and phone the site publishes itself ----------
EMAIL = r"[A-Za-z0-9._%+-]+@[A-Za-z0-9-]+(?:\.[A-Za-z0-9-]+)*\.[A-Za-z]{2,}"
JUNK_EMAIL = r"\.(png|jpe?g|gif|webp|svg|css|js)$|example\.|sentry|wixpress|@domain\.|yourdomain|@email\.|u003e"
BEST_INBOX = r"^(sales|partner|business|bd|founder|ceo|hello|contact|info|enquir|inquir)"
WORST_INBOX = r"^(support|care|help|order|return|refund|no-?reply)"
PHONE = r"(?:\+91[\s-]?|\b0)?[6-9]\d{4}[\s-]?\d{5}\b|\b1800[\s-]?\d{3}[\s-]?\d{4}\b"

def visible_text(html):
    return re.sub(r"<[^>]+>", " ", re.sub(r"<(script|style)\b.*?</\1>", " ", html, flags=re.S | re.I))

def cf_decode(hexstr):
    """Cloudflare hides emails as data-cfemail="<hex>": the first byte is an XOR key for the rest."""
    b = bytes.fromhex(hexstr)
    return "".join(chr(c ^ b[0]) for c in b[1:])

def norm_phone(p):
    d = re.sub(r"\D", "", p)
    if d.startswith("1800"): return d
    if len(d) == 12 and d.startswith("91"): d = d[2:]
    if len(d) == 11 and d.startswith("0"): d = d[1:]
    return "+91" + d if len(d) == 10 else None

def extract_contacts(html, domain):
    """Return (emails best-first, phones) published on a page: mailto/tel links, structured data, visible text."""
    text = visible_text(html)
    emails = re.findall(r"mailto:(" + EMAIL + ")", html) + re.findall(EMAIL, text)
    emails += re.findall(r'"email\\*"\s*:\s*\\*"(' + EMAIL + ")", html)  # JSON-LD, possibly escaped
    emails += [cf_decode(h) for h in re.findall(r'(?:data-cfemail="|email-protection#)([0-9a-f]{4,})', html)]
    emails = list(dict.fromkeys(e.lower() for e in emails if not re.search(JUNK_EMAIL, e, re.I)))
    phones = re.findall(r'tel:([+\d][\d\s().-]{7,})', html) + re.findall(PHONE, text)
    phones += re.findall(r'telephone\\*"\s*:\s*\\*"([+\d][\d\s().-]{7,})', html)
    phones = list(dict.fromkeys(filter(None, map(norm_phone, phones))))
    return rank_emails(emails, domain), phones[:5]

def rank_emails(emails, domain):
    """Site's own domain first, then sales/hello/info-type inboxes, support/care-type inboxes last."""
    def key(e):
        own = e.endswith("@" + domain) or e.endswith("." + domain)
        tier = 0 if re.match(BEST_INBOX, e) else 2 if re.match(WORST_INBOX, e) else 1
        return (not own, tier)
    return sorted(emails, key=key)[:5]

async def find_contacts(client, domain, home_html):
    """Homepage first, then up to 3 contact/about pages it links to (or /contact-us). Stops once both are found."""
    url = f"https://{domain}"
    emails, phones, pages = *extract_contacts(home_html, domain), [url]
    links = re.findall(r'href="([^"#]*(?:contact|about|reach-us|get-in-touch)[^"#]*)"', home_html, re.I)
    links = [urljoin(url + "/", l) for l in links]
    links = [l for l in dict.fromkeys(links) if clean(l) == domain][:3] or [url + "/contact-us", url + "/contact"]
    for link in links:
        if emails and phones:
            break
        try:
            r = await get(client, link, timeout=10)
            if r.status_code != 200:
                continue
        except Exception:
            continue
        e, p = extract_contacts(r.text, domain)
        emails = rank_emails(list(dict.fromkeys(emails + e)), domain)
        phones = list(dict.fromkeys(phones + p))[:5]
        pages.append(link)
    return emails, phones, pages

async def headless_scan(browser, domain, pdp, ev):
    ctx = await browser.new_context(user_agent=UA["User-Agent"], locale="en-IN")
    page = await ctx.new_page()
    page.on("request", lambda req: evidence(req.url, "network:" + req.url[:120], ev))
    try:
        start = pdp or f"https://{domain}"
        if not allowed(start):
            return "robots.txt disallows " + start
        await page.goto(start, timeout=30000, wait_until="domcontentloaded")
        for label in ["Buy it now", "Buy Now", "Add to cart", "Add to Cart", "ADD TO CART"]:
            btn = page.get_by_role("button", name=re.compile(label, re.I))
            if await btn.count():
                try:
                    await btn.first.click(timeout=5000)
                except Exception:
                    pass  # hidden or covered button: still try /checkout below
                break
        await page.wait_for_timeout(4000)
        # Shopify fallback. Most Shopify robots.txt files disallow /checkout, so this usually gets skipped.
        if "/checkout" not in page.url and allowed(f"https://{domain}/checkout"):
            await page.goto(f"https://{domain}/checkout", timeout=30000)
        await page.wait_for_timeout(6000)  # let checkout SDKs and payment widgets load
        evidence(await page.content(), "checkout:" + page.url, ev)
        # Never types a phone number, OTP or address. Detection stops here.
    except Exception as e:
        return str(e)[:200]
    finally:
        await ctx.close()

def clean(d):
    return d.strip().lower().replace("https://", "").replace("http://", "").replace("www.", "").strip("/").split("/")[0]

async def scan_one(client, browser, domain):
    """Scan one domain. Returns a JSON-safe dict with a verdict and the evidence behind it."""
    d, ev = clean(domain), {}
    out = {"domain": d, "scanned_at": datetime.now(timezone.utc).isoformat()}
    try:
        await load_robots(client, d)
        plat, passes, pdp, cat, reasons, count, html = await static_scan(client, d, ev)
    except RobotsDisallowed as e:
        return {**out, "icp_status": "ROBOTS_DISALLOWED", "priority": "NONE", "error": str(e)[:200]}
    except Exception as e:
        return {**out, "icp_status": "UNREACHABLE", "priority": "NONE", "error": str(e)[:200]}
    out.update(platform=plat, category=cat, shopify_products=count, icp_reasons=reasons)
    if not passes:
        out.update(icp_status="DISQUALIFIED", priority="NONE", signals=sorted(ev), evidence=ev,
                   export_recon_candidate=any(r.startswith("sells_internationally") for r in reasons))
        return out
    stage = "static"
    if verdict(ev) != "RAZORPAY" and cat != "saas" and browser is not None:
        err = await headless_scan(browser, d, pdp, ev)
        stage = "headless_failed" if err else "headless"
        if err: out["headless_error"] = err
    priority = verdict(ev)
    meaning = MEANING[priority]
    if stage == "headless_failed" and priority == "NOT_RAZORPAY":
        meaning = "Checkout scan failed, so not confirmed: " + out["headless_error"]
    if priority in ORDER:  # leads only: fetch the email and phone the site publishes
        out["emails"], out["phones"], out["contact_pages"] = await find_contacts(client, d, html)
    out.update(icp_status="QUALIFIED", priority=priority, priority_meaning=meaning,
               signals=sorted(ev), evidence=ev, stage=stage)
    return out

async def scan_many(domains, headless=True, concurrency=8, on_result=None):
    domains = list(dict.fromkeys(clean(d) for d in domains if d.strip()))
    results = []
    # Follow redirects everywhere: many stores redirect bare domains to www., including /products.json
    async with httpx.AsyncClient(headers=UA, follow_redirects=True) as client:
        pw = await async_playwright().start() if headless else None  # --no-headless never starts a browser
        browser = await pw.chromium.launch() if pw else None
        sem = asyncio.Semaphore(concurrency)

        async def run(d):
            async with sem:
                r = await scan_one(client, browser, d)
                results.append(r)
                if on_result:
                    on_result(r)

        try:
            await asyncio.gather(*(run(d) for d in domains))
        finally:
            if browser: await browser.close()
            if pw: await pw.stop()
    return results

def load_done(jsonl):
    """Resume support: results already saved in the .jsonl, minus UNREACHABLE ones so they get retried."""
    done = {}
    if os.path.exists(jsonl):
        for line in open(jsonl):
            try:
                r = json.loads(line)
            except ValueError:
                continue  # half-written line from a crash: that domain gets rescanned
            if r.get("icp_status") != "UNREACHABLE":
                done[r["domain"]] = r
    return done

def write_outputs(results, outfile):
    results = sorted(results, key=lambda r: ORDER.get(r.get("priority"), 9))
    header = ["domain", "emails", "phones", "platform", "category", "shopify_products", "icp_status", "priority",
              "priority_meaning", "signals", "icp_reasons"]
    row = lambda r: [r["domain"], ";".join(r.get("emails", [])), ";".join(r.get("phones", [])),
                     r.get("platform", ""), r.get("category", ""), r.get("shopify_products", ""),
                     r["icp_status"], r["priority"], r.get("priority_meaning", r.get("error", "")),
                     "|".join(r.get("signals", [])), ";".join(r.get("icp_reasons", []))]
    leads = [r for r in results if r["priority"] in ORDER]
    rest = [r for r in results if r not in leads]
    # Everything else is kept, not deleted: brands selling abroad are Export Recon leads
    for path, rows in ((outfile, leads), (outfile.replace(".csv", "") + "_rejected.csv", rest)):
        with open(path, "w", newline="") as f:
            w = csv.writer(f); w.writerow(header); w.writerows(row(r) for r in rows)
    with open(outfile.replace(".csv", "") + ".jsonl", "w") as f:  # full evidence, for agents
        f.writelines(json.dumps(r) + "\n" for r in results)
    write_xlsx(results, outfile.replace(".csv", "") + ".xlsx", ORDER)  # the human-facing report
    return len(leads), len(rest)

if __name__ == "__main__":
    # CLI. --json prints one JSON object per domain to stdout, so any agent or n8n node can parse it.
    ap = argparse.ArgumentParser(description="Find small India-only merchants that use Razorpay")
    ap.add_argument("infile"); ap.add_argument("outfile", nargs="?", default="results.csv")
    ap.add_argument("--json", action="store_true", help="stream JSON lines to stdout")
    ap.add_argument("--no-headless", action="store_true", help="fast scan only, no browser")
    a = ap.parse_args()
    emit = (lambda r: print(json.dumps(r), flush=True)) if a.json else (lambda r: print(r["domain"], r["priority"], file=sys.stderr))
    jsonl = a.outfile.replace(".csv", "") + ".jsonl"
    done = load_done(jsonl)
    if done:
        print(f"Resuming: {len(done)} domains already in {jsonl} are skipped (delete it to rescan)", file=sys.stderr)
    todo = [d for d in open(a.infile).read().split() if clean(d) not in done]
    with open(jsonl, "a") as log:  # each result is saved the moment it finishes, so a crash loses nothing
        def save(r):
            log.write(json.dumps(r) + "\n"); log.flush()
            emit(r)
        res = asyncio.run(scan_many(todo, headless=not a.no_headless, on_result=save))
    n_leads, n_rest = write_outputs(list(done.values()) + res, a.outfile)
    print(f"{n_leads} leads -> {a.outfile} | {n_rest} others -> *_rejected.csv", file=sys.stderr)
