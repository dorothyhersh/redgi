import re, os, json, asyncio, requests, pandas as pd
from urllib.parse import urljoin
from playwright.async_api import async_playwright, TimeoutError as PWTimeout

# ================= SETTINGS (environment variables override) =================
BASE = (os.getenv("BASE_URL") or "https://www.redgifs.com/explore").rstrip("/")
LIST_URL = os.getenv("LIST_URL") or (BASE + "/creators")
MODE = os.getenv("MODE") or "discover"                    # discover | seed | html
SEED = [s.strip() for s in (os.getenv("SEED") or "kyliedesire1,petrabanx").split(",") if s.strip()]
LIST_HTML = "creators.html"

TARGET_CREATORS = int(os.getenv("TARGET_CREATORS") or "5")
DEFAULT_LIMIT = os.getenv("DEFAULT_LIMIT") or "30"        # a number or "all"
PER_CREATOR = json.loads(os.getenv("PER_CREATOR") or "{}")  # {"kyliedesire1": "all", "petrabanx": 10, "x": 0}
MAX_STALE = 3              # stop after this many scrolls in a row with nothing new
SCROLL_WAIT_MS = 6000      # wait for lazy-loaded tiles after each scroll
ATTEMPTS = 3               # reload-and-retry per creator if below target
FETCH_WATCH_PAGE = (os.getenv("FETCH_WATCH_PAGE") or "false").lower() == "true"
RESET_STATUS = (os.getenv("RESET_STATUS") or "false").lower() == "true"
BLOCK_HEAVY = True
XLSX = "foodies_data.xlsx"
UA = ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
      "(KHTML, like Gecko) Chrome/124.0 Safari/537.36")

CREATOR_COLS = ["creator_path", "username", "display_name", "verified", "bio",
                "avatar_url", "post_count", "followers", "views", "links", "status"]
VIDEO_COLS = ["creator_path", "video_id", "title", "description", "hashtags",
              "watch_url", "thumbnail_url", "uploaded_at"]

SEL = {
    "display_name": ".creatorInfo .userName",
    "avatar": ".creatorInfo .profileImage",
    "stats": ".creatorInfo .profileStats span",
    "bio": ".creatorInfo .profileBio",
    "bio_more": ".creatorInfo .profileBioToggle",
    "social": ".creatorInfo .socialItem a",
    "tile": ".tileItem",
}

TILE_JS = """els => els.map(e => {
    const img = e.querySelector('img.thumbnail') || e.querySelector('img');
    return {
        id: e.getAttribute('data-feed-item-id'),
        href: e.querySelector('a.clickArea')?.getAttribute('href'),
        thumb: (img?.getAttribute('src') || img?.currentSrc || img?.getAttribute('data-src') || '').trim(),
        label: e.querySelector('a.clickArea')?.getAttribute('aria-label')
    };
})"""

# ================= WORKBOOK (resume) =================
if os.path.exists(XLSX):
    creators = pd.read_excel(XLSX, "Creators", dtype=str).fillna("")
    videos = pd.read_excel(XLSX, "Videos", dtype=str).fillna("")
else:
    creators = pd.DataFrame(columns=CREATOR_COLS)
    videos = pd.DataFrame(columns=VIDEO_COLS)

def save():
    with pd.ExcelWriter(XLSX, engine="openpyxl") as xw:
        creators.to_excel(xw, sheet_name="Creators", index=False)
        videos.to_excel(xw, sheet_name="Videos", index=False)

# ================= HELPERS =================
def limit_for(path):
    """None = all videos, 0 = profile only, N = up to N videos"""
    v = PER_CREATOR.get(path.rsplit("/", 1)[-1], DEFAULT_LIMIT)
    return None if str(v).lower() == "all" else int(v)

def expected_for(lim, profile):
    pc = int(profile["post_count"]) if profile["post_count"].isdigit() else None
    if lim is None:
        return pc
    return min(lim, pc) if pc is not None else lim

def tags_from(text):
    return " ".join(sorted(set(t.lower() for t in re.findall(r"#\w+", text or ""))))

def stat_num(text):
    m = re.search(r"([\d,.]+)\s*([KkMm]?)", text or "")
    if not m: return ""
    n = float(m.group(1).replace(",", ""))
    n *= {"k": 1_000, "m": 1_000_000}.get(m.group(2).lower(), 1)
    return str(int(n))

def add_creator_paths(paths):
    global creators
    known, added = set(creators["creator_path"]), 0
    for h in paths:
        if len(creators) >= TARGET_CREATORS: break
        if not h or not h.startswith("/users/") or h in known: continue
        known.add(h)
        creators.loc[len(creators)] = [h, h.rsplit("/", 1)[-1], "", "", "", "", "", "", "", "", "pending"]
        added += 1
    save()
    print(f"added {added} new creators; total {len(creators)} (target {TARGET_CREATORS})")

async def block_heavy(route):
    if route.request.resource_type in ("image", "media", "font"):
        await route.abort()
    else:
        await route.continue_()

async def new_page(p):
    b = await p.chromium.launch(headless=True, args=["--no-sandbox"])
    ctx = await b.new_context(user_agent=UA, viewport={"width": 1366, "height": 900}, locale="en-US")
    page = await ctx.new_page()
    if BLOCK_HEAVY:
        await page.route("**/*", block_heavy)
    return b, page

async def debug_dump(page, tag):
    tag = re.sub(r"\W+", "_", tag)[:40]
    try:
        await page.screenshot(path=f"debug_{tag}.png", full_page=True)
        open(f"debug_{tag}.html", "w", encoding="utf-8").write(await page.content())
        print(f"  saved debug_{tag}.png / .html (title: {await page.title()!r})")
    except Exception as e:
        print("  could not save debug:", e)

async def safe_goto(page, url, selector, tries=3):
    for attempt in range(1, tries + 1):
        try:
            resp = await page.goto(url, wait_until="domcontentloaded", timeout=60000)
            status = resp.status if resp else None
            if status in (403, 429, 503):
                print(f"  blocked by site (HTTP {status}) at {url}")
                await debug_dump(page, url.rsplit("/", 1)[-1] or "page")
                return False
            await page.wait_for_selector(selector, timeout=45000)
            return True
        except PWTimeout:
            print(f"  attempt {attempt}/{tries} timed out: {url}")
            await page.wait_for_timeout(3000 * attempt)
        except Exception as e:
            print(f"  attempt {attempt}/{tries} error: {type(e).__name__}: {str(e)[:120]}")
            await page.wait_for_timeout(3000 * attempt)
    await debug_dump(page, url.rsplit("/", 1)[-1] or "page")
    return False

async def collect_items(page, selector, js, key, enough, label=""):
    """Scroll and collect items WHILE scrolling. Stops after MAX_STALE scrolls
    in a row with nothing new, or as soon as `enough` unique items are collected."""
    found = {}

    async def grab():
        for it in await page.eval_on_selector_all(selector, js):
            k = it.get(key)
            if k and k not in found:
                found[k] = it

    await grab()
    stale = 0
    for _ in range(1000):                                  # hard safety cap
        if len(found) >= enough or stale >= MAX_STALE:
            break
        before = len(found)
        await page.evaluate("window.scrollTo(0, document.body.scrollHeight)")
        await page.mouse.wheel(0, 3000)
        for _ in range(SCROLL_WAIT_MS // 500):             # wait for lazy-load
            await page.wait_for_timeout(500)
            await grab()
            if len(found) > before:
                break
        stale = 0 if len(found) > before else stale + 1
        print(f"  {label} scroll -> {len(found)} found (stale {stale}/{MAX_STALE})")
    return list(found.values())

# ================= STEP 1: creator paths =================
async def paths_from_live():
    async with async_playwright() as p:
        b, page = await new_page(p)
        paths = []
        if await safe_goto(page, LIST_URL, ".gifList .tileItem a.clickArea"):
            items = await collect_items(
                page, ".gifList .tileItem",
                "els => els.map(e => ({href: e.querySelector('a.clickArea')?.getAttribute('href')}))",
                key="href", enough=TARGET_CREATORS + 10, label="creators")
            paths = [i["href"] for i in items if i["href"].startswith("/users/")]
        await b.close()
    return paths

def paths_from_html(file):
    from bs4 import BeautifulSoup
    if not os.path.exists(file):
        print(f"  {file} not found"); return []
    soup = BeautifulSoup(open(file, encoding="utf-8").read(), "lxml")
    out = []
    for a in soup.select(".gifList .tileItem a.clickArea"):
        h = a.get("href")
        if h and h.startswith("/users/") and h not in out:
            out.append(h)
    return out

def vault_seed():
    """usernames other projects appended to seed.txt on your site"""
    root, key = os.getenv("VAULT_ROOT"), os.getenv("VAULT_API_KEY")
    if not (root and key): return []
    try:
        r = requests.get(f"{root.rstrip('/')}/seed.txt", headers={"X-API-Key": key}, timeout=30)
        if r.status_code != 200: return []
        return [l.strip().lstrip("@").strip("/").split("/")[-1]
                for l in r.text.splitlines() if l.strip() and not l.startswith("#")]
    except Exception:
        return []

def paths_from_seed():
    names = SEED + vault_seed()
    return [f"/users/{u.strip().strip('/')}" for u in dict.fromkeys(names) if u.strip()]

async def get_creator_paths():
    need = TARGET_CREATORS - len(creators)
    if need <= 0:
        print("creator target already met"); return
    if MODE == "discover":
        paths = await paths_from_live()
        if len(paths) < need:
            print("live discovery found too few -> adding saved HTML, then seed list")
            paths += paths_from_html(LIST_HTML) + paths_from_seed()
    elif MODE == "html":
        paths = paths_from_html(LIST_HTML)
    else:
        paths = paths_from_seed()
    add_creator_paths(paths)

# ================= STEP 2: profile + video tiles =================
async def read_profile(page):
    try:
        btn = await page.query_selector(SEL["bio_more"])
        if btn: await btn.click(timeout=2000)
    except Exception:
        pass
    profile = await page.evaluate("""(S) => {
        const q = s => document.querySelector(s);
        const stats = {};
        document.querySelectorAll(S.stats).forEach(sp => {
            const num = sp.querySelector('strong')?.textContent.trim() || '';
            stats[sp.textContent.replace(num, '').trim().toLowerCase()] = num;
        });
        const name = q(S.display_name);
        return {
            display_name: name ? [...name.childNodes].filter(n => n.nodeType === 3)
                                 .map(n => n.textContent).join('').trim() : '',
            verified: q('.creatorInfo .VerifiedIcon') ? 'yes' : 'no',
            avatar_url: q(S.avatar)?.getAttribute('src') || '',
            bio: q(S.bio)?.textContent.trim() || '',
            post_count: stats['posts'] || '',
            followers: stats['followers'] || '',
            views: stats['views'] || '',
            links: [...document.querySelectorAll(S.social)]
                .map(a => a.querySelector('.link')?.textContent.trim())
                .filter(Boolean).join(' | ')
        };
    }""", SEL)
    for k in ("post_count", "followers", "views"):
        profile[k] = stat_num(profile[k])
    return profile

async def scrape_creator(page, path, need):
    if not await safe_goto(page, urljoin(BASE + "/", path), SEL["tile"]):
        return None
    profile = await read_profile(page)
    tile_sel = ".ProfileGifList .tileItem" if await page.locator(".ProfileGifList .tileItem").count() else SEL["tile"]
    tiles = await collect_items(page, tile_sel, TILE_JS, key="id", enough=need,
                                label=path.rsplit("/", 1)[-1])
    return profile, tiles

# ================= STEP 3: /watch/ page (optional) =================
async def watch_details(page, url):
    await page.goto(url, wait_until="domcontentloaded", timeout=60000)
    await page.wait_for_timeout(1500)
    return await page.evaluate("""() => ({
        title: document.querySelector('meta[property="og:title"]')?.content || document.title || '',
        desc: document.querySelector('meta[property="og:description"]')?.content
              || document.querySelector('meta[name="description"]')?.content || '',
        time: document.querySelector('time')?.getAttribute('datetime') || ''
    })""")

# ================= RUN =================
async def run():
    global creators, videos
    if RESET_STATUS:
        creators["status"] = "pending"; save()

    await get_creator_paths()
    pending = creators[creators.status != "done"]["creator_path"].tolist()
    print("creators to process:", len(pending))

    async with async_playwright() as p:
        b, page = await new_page(p)
        for path in pending:
            lim = limit_for(path)
            print(f"-> {path}  (limit: {'all' if lim is None else lim})")
            i = creators.index[creators.creator_path == path][0]
            collected, profile = {}, None
            need = 10**9 if lim is None else lim + 10

            for attempt in range(1, ATTEMPTS + 1):
                have = int((videos["creator_path"] == path).sum())
                result = await scrape_creator(page, path, need=need)
                if result is None:
                    print(f"  attempt {attempt}/{ATTEMPTS}: page did not load"); continue
                profile, tiles = result
                known = set(videos["video_id"])
                for t in tiles:
                    if t["id"] and t["id"] not in known:
                        collected.setdefault(t["id"], t)
                exp = expected_for(lim, profile)
                if exp is None or have + len(collected) >= exp:
                    break
                print(f"  attempt {attempt}/{ATTEMPTS}: {have + len(collected)}/{exp} -> retrying")

            if not profile:
                print("  skipped (never loaded)"); continue
            for k, v in profile.items():
                creators.at[i, k] = v

            have = int((videos["creator_path"] == path).sum())
            todo = list(collected.values())
            if lim is not None:
                todo = todo[:max(0, lim - have)]

            for t in todo:
                watch_url = urljoin(BASE + "/", t["href"] or f"/watch/{t['id']}")
                m = re.search(r"uploaded by .+? on (.+)$", t["label"] or "")
                uploaded = m.group(1) if m else ""
                title = re.sub(r"\s*uploaded by .*$", "", t["label"] or "").replace(t["id"], "").strip()
                desc = ""
                if FETCH_WATCH_PAGE:
                    try:
                        d = await watch_details(page, watch_url)
                        title, desc = d["title"] or title, d["desc"]
                        uploaded = d["time"] or uploaded
                    except Exception as e:
                        print("  watch page skipped:", t["id"], str(e)[:80])
                    await page.wait_for_timeout(1200)
                videos.loc[len(videos)] = [path, t["id"], title, desc,
                                           tags_from(f"{title} {desc}"),
                                           watch_url, t["thumb"], uploaded]

            total = have + len(todo)
            exp = expected_for(lim, profile)
            creators.at[i, "status"] = "done" if (exp is None or total >= exp) else "partial"
            save()
            print(f"  {creators.at[i, 'status']}: {total} videos (posts on profile: {profile['post_count'] or '?'})")
        await b.close()

    print("\nfinished. creators:", len(creators), "| videos:", len(videos))
    if len(videos):
        print(videos.groupby("creator_path").size())

asyncio.run(run())
