import asyncio, json
import httpx
import pg_detector as p

p.POLITE_DELAY = p.RETRY_BACKOFF = 0  # no sleeping in tests


def client(handler):
    return httpx.AsyncClient(transport=httpx.MockTransport(handler), follow_redirects=True)  # as in scan_many


def test_big_brand_blocklist_matches_domain_and_subdomains_only():
    assert p.qualify("myntra.com", "")[2] == ["big_brand_blocklist"]
    assert p.qualify("shop.myntra.com", "")[2] == ["big_brand_blocklist"]
    assert "big_brand_blocklist" not in p.qualify("notmyntra.com", "")[2]


def test_inr_store_currency_qualifies_dot_com_store():
    html = 'Shopify.currency = {"active":"INR","rate":"1.0"}; Rs. 999 kurta'
    assert p.qualify("bluetokaicoffee.com", html)[0] is True
    assert "weak_india_signal(1)" in p.qualify("bluetokaicoffee.com", "Rs. 999 kurta")[2]


def test_image_paths_are_not_magento():
    assert p.platform_of('<img type="image/png">') == "unknown"
    assert p.platform_of('<script src="/static/mage/cookies.js">') == "magento"


def test_verdict_order():
    assert p.verdict({"razorpay": 1, "gokwik": 1}) == "RAZORPAY"
    assert p.verdict({"razorpay_weak": 1, "gokwik": 1}) == "RAZORPAY_WEAK"
    assert p.verdict({"shiprocket_fastrr": 1}) == "UNKNOWN_CHECKOUT_LAYER"
    assert p.verdict({}) == "NOT_RAZORPAY"
    assert "razorpay" in p.match('["RazorpaySdkProvider"]')


def test_get_retries_429_then_succeeds():
    calls = []
    def handler(req):
        calls.append(1)
        return httpx.Response(429 if len(calls) < 2 else 200, text="ok")
    async def run():
        async with client(handler) as c:
            return await p.get(c, "https://x.in/")
    assert asyncio.run(run()).status_code == 200 and len(calls) == 2


def test_get_retries_network_errors_then_raises():
    calls = []
    def handler(req):
        calls.append(1)
        raise httpx.ConnectError("down")
    async def run():
        async with client(handler) as c:
            await p.get(c, "https://x.in/")
    try:
        asyncio.run(run())
        assert False, "should raise"
    except httpx.ConnectError:
        assert len(calls) == 3


def scan(routes):
    def handler(req):
        status, text = routes.get(req.url.path, (404, ""))
        return httpx.Response(status, text=text)
    async def run():
        async with client(handler) as c:
            return await p.scan_one(c, None, "shop.in")
    return asyncio.run(run())


def test_blocked_homepage_is_unreachable_not_disqualified():
    assert scan({"/": (403, "Access denied")})["icp_status"] == "UNREACHABLE"


def test_robots_disallow_is_respected():
    r = scan({"/robots.txt": (200, "User-agent: *\nDisallow: /"), "/": (200, "₹ +91 98765")})
    assert r["icp_status"] == "ROBOTS_DISALLOWED"


def test_checkout_layer_store_is_unknown_not_negative():
    html = '₹ 999 Cash on Delivery kurta <script src="https://pdp.gokwik.co/x.js"></script>'
    r = scan({"/": (200, html)})
    assert r["icp_status"] == "QUALIFIED" and r["priority"] == "UNKNOWN_CHECKOUT_LAYER"


SHOP = '<script src="https://cdn.shopify.com/x.js"></script> ₹ 999 Cash on Delivery kurta'


def test_shopify_products_json_redirect_is_followed_and_fetched_once(monkeypatch):
    monkeypatch.setattr(p, "EXCLUDED_PLATFORMS", set())  # Shopify size logic, tested with exclusion off
    hits = []
    def handler(req):
        hits.append(req.url.path)
        if req.url.host == "shop.in" and req.url.path == "/products.json":
            return httpx.Response(301, headers={"location": "https://www.shop.in/products.json"})
        if req.url.path == "/products.json":
            return httpx.Response(200, json={"products": [{"handle": "kurta-1"}] * 3})
        if req.url.path == "/":
            return httpx.Response(200, text=SHOP)
        return httpx.Response(404)
    async def run():
        async with client(handler) as c:
            return await p.scan_one(c, None, "shop.in")
    r = asyncio.run(run())
    assert r["shopify_products"] == 3 and "catalog_size_unknown" not in r["icp_reasons"]
    assert hits.count("/products.json") == 2  # bare domain + its www. redirect, no second lookup
    assert "/products/kurta-1" in hits


def test_blocked_products_json_is_flagged_unknown(monkeypatch):
    monkeypatch.setattr(p, "EXCLUDED_PLATFORMS", set())  # Shopify size logic, tested with exclusion off
    r = scan({"/": (200, SHOP)})
    assert r["shopify_products"] is None and "catalog_size_unknown" in r["icp_reasons"]


def test_sitemap_counts_products_when_products_json_missing(monkeypatch):
    monkeypatch.setattr(p, "EXCLUDED_PLATFORMS", set())  # Shopify size logic, tested with exclusion off
    r = scan({"/": (200, SHOP),
              "/sitemap.xml": (200, "<loc>https://shop.in/sitemap_products_1.xml?from=1&amp;to=9</loc>"),
              "/sitemap_products_1.xml": (200, "<url><loc>a</loc></url>" * 1200)})
    assert r["shopify_products"] == 1200 and r["icp_status"] == "DISQUALIFIED"


def test_shopify_and_woocommerce_are_excluded_up_front():
    r = scan({"/": (200, SHOP)})
    assert r["icp_status"] == "DISQUALIFIED" and r["icp_reasons"] == ["platform_excluded(shopify)"]
    assert scan({"/": (200, "wp-content/plugins/woocommerce ₹")})["icp_reasons"] == ["platform_excluded(woocommerce)"]


def test_extract_contacts():
    html = """<a href="mailto:care@shop.in">x</a> <a href="tel:+91 98765 43210">call</a>
      <p>Write to hello@shop.in or partner@gmail.com</p> <img src="logo@2x.png">
      <span data-cfemail="%s"></span>
      <script>var id = 9123456789; var e = "dev@sentry.io";</script>
      <script type="application/ld+json">{"telephone":"+91-80-4567-8901"}</script>""" % (
        "2a" + "".join("%02x" % (ord(c) ^ 0x2a) for c in "sales@shop.in"))
    emails, phones = p.extract_contacts(html, "shop.in")
    assert emails == ["hello@shop.in", "sales@shop.in", "care@shop.in", "partner@gmail.com"]  # same tier keeps page order
    assert phones == ["+919876543210", "+918045678901"]  # the number inside <script> is ignored


def test_lead_gets_contacts_from_linked_contact_page():
    home = '₹ 999 Cash on Delivery kurta <script src="https://checkout.razorpay.com/v1/checkout.js"></script>' \
           '<a href="/pages/contact-us">Contact</a>'
    r = scan({"/": (200, home), "/pages/contact-us": (200, "Mail info@shop.in or call 98765 43210")})
    assert r["priority"] == "RAZORPAY"
    assert r["emails"] == ["info@shop.in"] and r["phones"] == ["+919876543210"]


def test_resume_skips_done_and_retries_unreachable(tmp_path):
    f = tmp_path / "r.jsonl"
    f.write_text(json.dumps({"domain": "a.in", "icp_status": "QUALIFIED"}) + "\n"
                 + json.dumps({"domain": "b.in", "icp_status": "UNREACHABLE"}) + "\n"
                 + '{"domain": "c.in", "icp_st')  # half-written line from a crash
    assert set(p.load_done(str(f))) == {"a.in"}


def test_xlsx_keeps_outreach_columns_on_rebuild(tmp_path):
    from openpyxl import load_workbook
    import excel_report
    lead = {"domain": "a.in", "priority": "RAZORPAY", "icp_status": "QUALIFIED", "emails": ["hi@a.in"],
            "phones": [], "evidence": {"razorpay": {"snippet": "checkout.razorpay.com", "source": "https://a.in"}}}
    other = {"domain": "b.in", "priority": "NONE", "icp_status": "UNREACHABLE", "error": "timeout"}
    path = str(tmp_path / "r.xlsx")
    excel_report.write_xlsx([lead, other], path, p.ORDER)
    wb = load_workbook(path); wb["Leads"]["F2"], wb["Leads"]["G2"] = "Replied", "call Monday"; wb.save(path)
    excel_report.write_xlsx([lead, other], path, p.ORDER)
    wb = load_workbook(path)
    assert [c.value for c in wb["Leads"][2]][:7] == ["a.in", "RAZORPAY", "hi@a.in", None, None, "Replied", "call Monday"]
    assert wb["Rejected"]["A2"].value == "b.in" and wb["Rejected"]["B2"].value == "UNREACHABLE"
