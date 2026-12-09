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


def test_shopify_products_json_redirect_is_followed_and_fetched_once():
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


def test_blocked_products_json_is_flagged_unknown():
    r = scan({"/": (200, SHOP)})
    assert r["shopify_products"] is None and "catalog_size_unknown" in r["icp_reasons"]


def test_sitemap_counts_products_when_products_json_missing():
    r = scan({"/": (200, SHOP),
              "/sitemap.xml": (200, "<loc>https://shop.in/sitemap_products_1.xml?from=1&amp;to=9</loc>"),
              "/sitemap_products_1.xml": (200, "<url><loc>a</loc></url>" * 1200)})
    assert r["shopify_products"] == 1200 and r["icp_status"] == "DISQUALIFIED"


def test_resume_skips_done_and_retries_unreachable(tmp_path):
    f = tmp_path / "r.jsonl"
    f.write_text(json.dumps({"domain": "a.in", "icp_status": "QUALIFIED"}) + "\n"
                 + json.dumps({"domain": "b.in", "icp_status": "UNREACHABLE"}) + "\n"
                 + '{"domain": "c.in", "icp_st')  # half-written line from a crash
    assert set(p.load_done(str(f))) == {"a.in"}
