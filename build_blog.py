#!/usr/bin/env python3
"""
Tự động đọc tab BaiViet từ Google Sheets Mộc 1650 và xuất:
  - blog/<slug>.html  (mỗi bài 1 trang HTML tĩnh chuẩn SEO + Schema Article)
  - blog/index.html   (trang mục lục tất cả bài viết)
  - sitemap.xml       (gồm trang chủ, /blog/ và toàn bộ bài viết)
  - robots.txt

Chạy tự động hằng ngày trên GitHub Actions (không cần cài thêm thư viện ngoài):
  python3 build_blog.py

Hoặc chạy từ file Excel nội bộ khi khởi tạo:
  python3 build_blog.py --xlsx path/to/moc1650_sheet.xlsx
"""
import argparse
import csv
import datetime
import html
import io
import json
import os
import re
import unicodedata
import urllib.request

SITE_URL = "https://moc1650.com"
BRAND_NAME = "Mộc 1650 Roastery & Farm"
SHEET_ID = "1xSVpozMYwaI9Ctw6qfxuR0cd--7TNeWVeKJennwivFk"
CSV_URL = (
    f"https://docs.google.com/spreadsheets/d/{SHEET_ID}"
    "/gviz/tq?sheet=BaiViet&headers=1&tqx=out:csv"
)
LOGO_URL = "https://lh3.googleusercontent.com/d/1zqC_YyBBce45885c5cbZVBTYSJGRcAbf=w512"
FAVICON_URL = "https://drive.google.com/thumbnail?id=1zqC_YyBBce45885c5cbZVBTYSJGRcAbf&sz=w128"
DEFAULT_COVER = "https://lh3.googleusercontent.com/d/1P0uLjifACRf1AkIlF3ib5s0zkckHEfl2=w1200"


def slugify(text: str) -> str:
    text = str(text or "").strip().lower()
    text = text.replace("đ", "d").replace("Đ", "d")
    text = unicodedata.normalize("NFD", text)
    text = "".join(ch for ch in text if unicodedata.category(ch) != "Mn")
    text = re.sub(r"[^a-z0-9]+", "-", text)
    return text.strip("-")[:80] or "bai-viet"


def parse_date(raw: str):
    """Trả về (iso_yyyy_mm_dd, display_dd_mm_yyyy)."""
    s = str(raw or "").strip()
    today = datetime.date.today()
    if not s:
        return today.isoformat(), today.strftime("%d/%m/%Y")

    # Serial date Google Sheets/Excel
    if re.fullmatch(r"\d{5}(?:\.\d+)?", s):
        serial = float(s)
        if 30000 <= serial <= 80000:
            d = datetime.date(1899, 12, 30) + datetime.timedelta(days=int(round(serial)))
            return d.isoformat(), d.strftime("%d/%m/%Y")

    # YYYY-MM-DD
    m_iso = re.match(r"^(\d{4})-(\d{1,2})-(\d{1,2})", s)
    if m_iso:
        y, mo, d = int(m_iso.group(1)), int(m_iso.group(2)), int(m_iso.group(3))
        dt = datetime.date(y, mo, d)
        return dt.isoformat(), dt.strftime("%d/%m/%Y")

    # DD/MM/YYYY
    m_vn = re.search(r"(\d{1,2})[/-](\d{1,2})[/-](\d{4})", s)
    if m_vn:
        d, mo, y = int(m_vn.group(1)), int(m_vn.group(2)), int(m_vn.group(3))
        if mo > 12 and d <= 12:
            d, mo = mo, d
        dt = datetime.date(y, mo, d)
        return dt.isoformat(), dt.strftime("%d/%m/%Y")

    return today.isoformat(), s


def clean_inline_md(text: str) -> str:
    esc = html.escape(text)
    esc = re.sub(r"\*\*([^*]+)\*\*", r"<strong>\1</strong>", esc)
    # Chuyển link Markdown nội bộ [chữ hiển thị](https://moc1650.com/... hoặc /...) thành thẻ <a> chuẩn SEO
    esc = re.sub(
        r"\[([^\]]+)\]\((https://moc1650\.com[^\s)]*|/[^\s)]*)\)",
        r'<a href="\2" class="text-roast underline underline-offset-2 hover:text-pine">\1</a>',
        esc,
    )
    return esc


def markdown_to_html(raw: str) -> str:
    lines = str(raw or "").replace("\r\n", "\n").split("\n")
    parts = []
    in_list = False

    def close_list():
        nonlocal in_list
        if in_list:
            parts.append("</ul>")
            in_list = False

    for raw_line in lines:
        line = raw_line.strip()
        if not line:
            close_list()
            continue
        if re.match(r"^###\s+", line):
            close_list()
            h3_txt = clean_inline_md(re.sub(r'^###\s+', '', line))
            parts.append(f"<h3>{h3_txt}</h3>")
        elif re.match(r"^##\s+", line):
            close_list()
            h2_txt = clean_inline_md(re.sub(r'^##\s+', '', line))
            parts.append(f"<h2>{h2_txt}</h2>")
        elif re.match(r"^\d+\.\s+[A-ZÀ-Ỹ0-9\s()–\-:,./]{6,}$", line) and len(line) < 115:
            close_list()
            parts.append(f"<h2>{html.escape(line)}</h2>")
        elif re.match(r"^[•\-*]\s+", line):
            if not in_list:
                parts.append("<ul>")
                in_list = True
            li_txt = clean_inline_md(re.sub(r'^[•\-*]\s+', '', line))
            parts.append(f"<li>{li_txt}</li>")
        else:
            close_list()
            parts.append(f"<p>{clean_inline_md(line)}</p>")
    close_list()
    return "\n".join(parts)


def fetch_rows_from_csv_url(url: str):
    req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0 Moc1650BlogBuilder/1.0"})
    with urllib.request.urlopen(req, timeout=25) as resp:
        raw = resp.read().decode("utf-8-sig")
    return list(csv.reader(io.StringIO(raw)))


def fetch_rows_from_xlsx(xlsx_path: str):
    import openpyxl  # Chỉ dùng khi chạy local với --xlsx
    wb = openpyxl.load_workbook(xlsx_path, data_only=True)
    ws = wb["BaiViet"]
    return [["" if c is None else str(c).strip() for c in row] for row in ws.iter_rows(values_only=True)]


def normalize_header(h: str) -> str:
    return slugify(h).replace("-", "")


def load_articles(rows):
    if not rows or len(rows) < 2:
        return []
    headers = [normalize_header(h) for h in rows[0]]

    def col_idx(names, default=-1):
        for n in names:
            if n in headers:
                return headers.index(n)
        return default

    i_title = col_idx(["tieude", "title"], 0)
    i_cat = col_idx(["chuyenmuc", "category"], 1)
    i_excerpt = col_idx(["tomtat", "excerpt"], 2)
    i_body = col_idx(["noidung", "content"], 3)
    i_img = col_idx(["hinhanh", "image"], 4)
    i_date = col_idx(["ngaydang", "date"], 5)
    i_tags = col_idx(["tukhoa", "tags"], 6)
    i_slug = col_idx(["machude", "slug"], 7)

    seen_slugs = set()
    seen_titles = set()
    articles = []

    def cell(r, i):
        return str(r[i]).strip() if 0 <= i < len(r) and r[i] is not None else ""

    for r in rows[1:]:
        title = cell(r, i_title)
        if not title:
            continue
        t_norm = slugify(title)
        if t_norm in seen_titles:
            continue
        body = cell(r, i_body)
        if not body:
            continue

        raw_slug = cell(r, i_slug)
        slug = slugify(raw_slug) if raw_slug else t_norm
        base_slug = slug
        counter = 2
        while slug in seen_slugs:
            slug = f"{base_slug}-{counter}"
            counter += 1

        seen_titles.add(t_norm)
        seen_slugs.add(slug)

        iso_date, display_date = parse_date(cell(r, i_date))
        excerpt = cell(r, i_excerpt) or (body[:155].rsplit(" ", 1)[0] + "...")
        image = cell(r, i_img) or DEFAULT_COVER
        cat = cell(r, i_cat) or "Kiến thức Cà phê"
        tags = [t.strip() for t in cell(r, i_tags).split(",") if t.strip()]
        read_min = max(2, round(len(body.split()) / 220))

        articles.append({
            "title": title,
            "slug": slug,
            "category": cat,
            "excerpt": excerpt,
            "body": body,
            "image": image,
            "iso_date": iso_date,
            "display_date": display_date,
            "tags": tags,
            "read_min": read_min,
        })

    articles.sort(key=lambda a: (a["iso_date"], a["slug"]), reverse=True)
    return articles


SHARED_HEAD = """<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<meta name="referrer" content="no-referrer">
<meta name="robots" content="index, follow, max-image-preview:large">
<link rel="icon" type="image/png" href="{favicon}">
<link rel="preconnect" href="https://fonts.googleapis.com">
<link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>
<link href="https://fonts.googleapis.com/css2?family=Faustina:ital,wght@0,400;0,500;0,600;0,700;1,400&family=Yeseva+One&display=swap" rel="stylesheet">
<script src="https://cdn.tailwindcss.com"></script>
<script>
tailwind.config = {{
  theme: {{
    extend: {{
      colors: {{
        pine: '#1E352F', 'pine-light': '#2B4A42',
        roast: '#9A5B2C', 'roast-light': '#B56E39',
        cream: '#FAF6F0', sand: '#EFE7DA', kraft: '#DFC9AA',
        espresso: '#241C17', mist: '#6E655F'
      }},
      fontFamily: {{ display: ['"Yeseva One"', 'serif'], body: ['"Faustina"', 'serif'] }}
    }}
  }}
}};
</script>
<style>
body {{ background:#FAF6F0; color:#241C17; font-family:'Faustina',serif; }}
h1,h2,h3,.font-display {{ font-family:'Yeseva One',serif; }}
.article-prose h2 {{ font-family:'Yeseva One',serif; font-size:1.45rem; line-height:1.35; color:#1E352F; margin:2rem 0 .75rem; }}
.article-prose h3 {{ font-family:'Yeseva One',serif; font-size:1.15rem; line-height:1.4; color:#9A5B2C; margin:1.4rem 0 .5rem; }}
.article-prose p {{ margin-bottom:1.05rem; line-height:1.85; font-size:1.08rem; }}
.article-prose ul {{ margin-bottom:1.15rem; padding-left:1.35rem; list-style:disc; }}
.article-prose li {{ margin-bottom:.45rem; line-height:1.75; font-size:1.05rem; }}
</style>"""

HEADER_HTML = """<header class="sticky top-0 z-40 bg-cream/95 backdrop-blur-md border-b border-espresso/10">
  <div class="max-w-6xl mx-auto px-4 sm:px-6 h-16 flex items-center justify-between gap-4">
    <a href="/" class="flex items-center gap-2.5 group shrink-0">
      <img src="{logo}" alt="Logo Mộc 1650" class="w-9 h-9 rounded-full object-cover border border-espresso/15">
      <div>
        <div class="font-display text-lg text-pine leading-none group-hover:text-roast">Mộc 1650</div>
        <div class="text-[10px] uppercase tracking-[0.18em] text-mist mt-0.5 font-semibold">Roastery &amp; Farm</div>
      </div>
    </a>
    <nav class="flex items-center gap-4 text-sm font-medium text-espresso/85">
      <a href="/blog/" class="hover:text-roast font-semibold text-pine">Nhật ký &amp; Blog</a>
      <a href="/#san-pham" class="px-4 py-2 rounded-full bg-pine text-cream hover:bg-pine-light text-xs sm:text-sm font-semibold">Xem sản phẩm</a>
    </nav>
  </div>
</header>"""

FOOTER_HTML = """<footer class="bg-pine text-cream/85 py-10 mt-16 border-t border-white/10">
  <div class="max-w-6xl mx-auto px-4 sm:px-6 flex flex-col sm:flex-row items-center justify-between gap-4 text-sm">
    <div><strong class="text-white font-display">Mộc 1650 Roastery &amp; Farm</strong> • Cầu Đất, Xuân Trường, Đà Lạt</div>
    <div class="flex items-center gap-4">
      <a href="/" class="hover:text-kraft">Trang chủ</a>
      <a href="/blog/" class="hover:text-kraft">Tất cả bài viết</a>
      <a href="https://zalo.me/0328931813" target="_blank" rel="noopener" class="text-kraft font-semibold hover:underline">Zalo: 0328 931 813</a>
    </div>
  </div>
</footer>"""


def render_article_page(art, related):
    canonical = f"{SITE_URL}/blog/{art['slug']}.html"
    schema = {
        "@context": "https://schema.org",
        "@graph": [
            {
                "@type": "Article",
                "@id": f"{canonical}#article",
                "headline": art["title"],
                "description": art["excerpt"],
                "image": [art["image"]],
                "datePublished": art["iso_date"],
                "dateModified": art["iso_date"],
                "inLanguage": "vi-VN",
                "author": {"@type": "Organization", "name": BRAND_NAME, "url": SITE_URL + "/"},
                "publisher": {
                    "@type": "Organization",
                    "name": BRAND_NAME,
                    "logo": {"@type": "ImageObject", "url": LOGO_URL},
                },
                "mainEntityOfPage": {"@type": "WebPage", "@id": canonical},
                "keywords": ", ".join(art["tags"]),
            },
            {
                "@type": "BreadcrumbList",
                "itemListElement": [
                    {"@type": "ListItem", "position": 1, "name": "Trang chủ", "item": SITE_URL + "/"},
                    {"@type": "ListItem", "position": 2, "name": "Kiến thức & Blog", "item": SITE_URL + "/blog/"},
                    {"@type": "ListItem", "position": 3, "name": art["title"], "item": canonical},
                ],
            },
        ],
    }

    tags_html = "".join(
        f'<span class="px-3 py-1 rounded-full bg-sand text-xs text-espresso/85">#{html.escape(tg)}</span>'
        for tg in art["tags"]
    )
    rel_parts = []
    for r in related:
        rel_parts.append(
            f'<a href="/blog/{r["slug"]}.html" class="group rounded-2xl bg-white border border-espresso/10 overflow-hidden shadow-sm hover:shadow-md transition-all flex flex-col">'
            f'<div class="aspect-[16/10] bg-sand overflow-hidden">'
            f'<img src="{html.escape(r["image"])}" alt="{html.escape(r["title"])}" loading="lazy" class="w-full h-full object-cover group-hover:scale-105 transition-transform duration-500">'
            f'</div>'
            f'<div class="p-4 flex-1 flex flex-col justify-between gap-2">'
            f'<span class="text-[11px] font-semibold text-roast">{html.escape(r["category"])}</span>'
            f'<h3 class="font-display text-base text-pine group-hover:text-roast leading-snug">{html.escape(r["title"])}</h3>'
            f'</div></a>'
        )
    rel_html = "".join(rel_parts)

    body_html = markdown_to_html(art["body"])
    kw_meta = html.escape(", ".join(art["tags"]))
    head_common = SHARED_HEAD.format(favicon=FAVICON_URL)
    header = HEADER_HTML.format(logo=LOGO_URL)
    tags_section = f'<div class="mt-8 pt-6 border-t border-espresso/10 flex flex-wrap gap-2">{tags_html}</div>' if tags_html else ""
    rel_section = f'<section class="mt-14"><h2 class="font-display text-2xl text-pine mb-5">Bài viết liên quan</h2><div class="grid grid-cols-1 sm:grid-cols-3 gap-5">{rel_html}</div></section>' if related else ""

    return f"""<!DOCTYPE html>
<html lang="vi">
<head>
{head_common}
<title>{html.escape(art['title'])} | Mộc 1650</title>
<meta name="description" content="{html.escape(art['excerpt'])}">
<meta name="keywords" content="{kw_meta}">
<link rel="canonical" href="{canonical}">
<meta property="og:locale" content="vi_VN">
<meta property="og:type" content="article">
<meta property="og:site_name" content="{BRAND_NAME}">
<meta property="og:url" content="{canonical}">
<meta property="og:title" content="{html.escape(art['title'])}">
<meta property="og:description" content="{html.escape(art['excerpt'])}">
<meta property="og:image" content="{html.escape(art['image'])}">
<meta name="twitter:card" content="summary_large_image">
<meta name="twitter:title" content="{html.escape(art['title'])}">
<meta name="twitter:description" content="{html.escape(art['excerpt'])}">
<meta name="twitter:image" content="{html.escape(art['image'])}">
<script type="application/ld+json">
{json.dumps(schema, ensure_ascii=False, indent=2)}
</script>
</head>
<body class="antialiased">
{header}
<main class="max-w-4xl mx-auto px-4 sm:px-6 pt-8 sm:pt-12">
  <nav class="text-xs sm:text-sm text-mist mb-5 flex flex-wrap items-center gap-1.5" aria-label="Breadcrumb">
    <a href="/" class="hover:text-pine">Trang chủ</a><span>›</span>
    <a href="/blog/" class="hover:text-pine">Kiến thức &amp; Blog</a><span>›</span>
    <span class="text-roast font-medium">{html.escape(art['category'])}</span>
  </nav>

  <article>
    <header class="space-y-4 mb-7">
      <div class="flex flex-wrap items-center gap-2 text-xs font-semibold">
        <span class="px-3 py-1 rounded-full bg-sand text-roast">{html.escape(art['category'])}</span>
        <span class="text-mist">{html.escape(art['display_date'])}</span>
        <span class="text-mist">• {art['read_min']} phút đọc</span>
      </div>
      <h1 class="font-display text-3xl sm:text-4xl text-pine leading-tight">{html.escape(art['title'])}</h1>
      <p class="p-4 rounded-2xl bg-sand/70 border-l-4 border-roast text-base italic text-espresso/90">{html.escape(art['excerpt'])}</p>
    </header>

    <div class="rounded-3xl overflow-hidden aspect-[16/9] bg-sand border border-espresso/10 shadow-sm mb-8">
      <img src="{html.escape(art['image'])}" alt="{html.escape(art['title'])}" class="w-full h-full object-cover">
    </div>

    <div class="article-prose text-espresso/90">
{body_html}
    </div>

    <div class="mt-10 p-6 sm:p-8 rounded-3xl bg-pine text-cream flex flex-col sm:flex-row sm:items-center justify-between gap-5">
      <div class="space-y-1.5">
        <div class="text-xs uppercase tracking-widest text-kraft font-bold">Mộc 1650 Roastery &amp; Farm</div>
        <div class="font-display text-xl sm:text-2xl text-white">Thưởng thức cà phê rang mộc mẻ mới 15h00</div>
        <p class="text-sm text-cream/85">Freeship đơn từ 1.000.000đ • Tặng 01 Cốc Mộc 1650 đơn từ 1.500.000đ (50 suất/tháng).</p>
      </div>
      <div class="flex flex-wrap gap-2.5 shrink-0">
        <a href="/#san-pham" class="px-5 py-3 rounded-full bg-kraft text-espresso font-bold text-sm hover:bg-amber-300">Xem sản phẩm</a>
        <a href="https://zalo.me/0328931813" target="_blank" rel="noopener" class="px-5 py-3 rounded-full bg-white/15 text-white border border-white/25 font-semibold text-sm hover:bg-white/25">Nhắn Zalo</a>
      </div>
    </div>

    {tags_section}
  </article>

  {rel_section}
</main>
{FOOTER_HTML}
</body>
</html>
"""


def render_blog_index(articles):
    canonical = f"{SITE_URL}/blog/"
    schema = {
        "@context": "https://schema.org",
        "@type": "CollectionPage",
        "@id": f"{canonical}#collection",
        "url": canonical,
        "name": "Nhật ký & Kiến thức Cà phê Cầu Đất | Mộc 1650",
        "description": "Tổng hợp bài viết về cà phê đặc sản Arabica Cầu Đất, cách pha chế, Trà Ô Long cao sơn và mật ong hoa cà phê từ Mộc 1650.",
        "inLanguage": "vi-VN",
    }
    card_parts = []
    for a in articles:
        card_parts.append(
            f'<a href="/blog/{a["slug"]}.html" class="group rounded-3xl bg-white border border-espresso/10 overflow-hidden shadow-sm hover:shadow-md transition-all flex flex-col">'
            f'<div class="aspect-[16/10] bg-sand overflow-hidden">'
            f'<img src="{html.escape(a["image"])}" alt="{html.escape(a["title"])}" loading="lazy" class="w-full h-full object-cover group-hover:scale-105 transition-transform duration-500">'
            f'</div>'
            f'<div class="p-5 flex-1 flex flex-col justify-between gap-3">'
            f'<div class="space-y-2">'
            f'<div class="flex items-center justify-between gap-2 text-xs">'
            f'<span class="px-2.5 py-1 rounded-full bg-sand text-roast font-semibold">{html.escape(a["category"])}</span>'
            f'<span class="text-mist">{html.escape(a["display_date"])}</span>'
            f'</div>'
            f'<h2 class="font-display text-lg text-pine group-hover:text-roast leading-snug">{html.escape(a["title"])}</h2>'
            f'<p class="text-sm text-mist leading-relaxed">{html.escape(a["excerpt"])}</p>'
            f'</div>'
            f'<span class="text-sm font-semibold text-pine group-hover:text-roast">Đọc bài chia sẻ →</span>'
            f'</div></a>'
        )
    cards = "\n".join(card_parts)
    head_common = SHARED_HEAD.format(favicon=FAVICON_URL)
    header = HEADER_HTML.format(logo=LOGO_URL)

    return f"""<!DOCTYPE html>
<html lang="vi">
<head>
{head_common}
<title>Kiến thức Cà phê &amp; Đặc sản Cầu Đất | Mộc 1650</title>
<meta name="description" content="Tổng hợp {len(articles)} bài viết chia sẻ kinh nghiệm chọn hạt Arabica, cách pha chế, Trà Ô Long cao sơn và mật ong hoa cà phê từ Mộc 1650 Cầu Đất Đà Lạt.">
<link rel="canonical" href="{canonical}">
<meta property="og:locale" content="vi_VN">
<meta property="og:type" content="website">
<meta property="og:site_name" content="{BRAND_NAME}">
<meta property="og:url" content="{canonical}">
<meta property="og:title" content="Kiến thức Cà phê &amp; Đặc sản Cầu Đất | Mộc 1650">
<meta property="og:description" content="Tổng hợp {len(articles)} bài viết chia sẻ từ xưởng rang và nông trại Mộc 1650 tại Cầu Đất, Đà Lạt.">
<meta property="og:image" content="{DEFAULT_COVER}">
<script type="application/ld+json">
{json.dumps(schema, ensure_ascii=False, indent=2)}
</script>
</head>
<body class="antialiased">
{header}
<main class="max-w-6xl mx-auto px-4 sm:px-6 pt-10 sm:pt-14">
  <div class="max-w-2xl mb-10 space-y-2">
    <div class="text-xs font-bold uppercase tracking-[0.2em] text-roast">Nhật ký xưởng rang &amp; nông trại</div>
    <h1 class="font-display text-3xl sm:text-4xl text-pine">Kiến thức Cà phê &amp; Đặc sản Cầu Đất</h1>
    <p class="text-base text-mist">Tổng hợp {len(articles)} bài viết hướng dẫn chọn hạt, pha chế chuẩn vị và câu chuyện nông sản từ độ cao 1.650m.</p>
  </div>
  <div class="grid grid-cols-1 md:grid-cols-2 lg:grid-cols-3 gap-6">
{cards}
  </div>
</main>
{FOOTER_HTML}
</body>
</html>
"""


def render_sitemap(articles):
    today = datetime.date.today().isoformat()
    latest = articles[0]["iso_date"] if articles else today
    entries = [
        f"""  <url>
    <loc>{SITE_URL}/</loc>
    <lastmod>{today}</lastmod>
    <changefreq>weekly</changefreq>
    <priority>1.0</priority>
  </url>""",
        f"""  <url>
    <loc>{SITE_URL}/blog/</loc>
    <lastmod>{latest}</lastmod>
    <changefreq>daily</changefreq>
    <priority>0.9</priority>
  </url>""",
    ]
    for a in articles:
        entries.append(
            f"""  <url>
    <loc>{SITE_URL}/blog/{a['slug']}.html</loc>
    <lastmod>{a['iso_date']}</lastmod>
    <changefreq>monthly</changefreq>
    <priority>0.8</priority>
  </url>"""
        )
    return (
        '<?xml version="1.0" encoding="UTF-8"?>\n'
        '<urlset xmlns="http://www.sitemaps.org/schemas/sitemap/0.9">\n'
        + "\n".join(entries)
        + "\n</urlset>\n"
    )


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--xlsx", help="Đọc từ file .xlsx nội bộ thay vì tải từ Google Sheets")
    parser.add_argument("--out", default=".", help="Thư mục gốc xuất file")
    args = parser.parse_args()

    rows = fetch_rows_from_xlsx(args.xlsx) if args.xlsx else fetch_rows_from_csv_url(CSV_URL)
    articles = load_articles(rows)
    if not articles:
        raise SystemExit("Không tìm thấy bài viết hợp lệ nào trong tab BaiViet.")

    blog_dir = os.path.join(args.out, "blog")
    os.makedirs(blog_dir, exist_ok=True)

    for name in os.listdir(blog_dir):
        if name.endswith(".html"):
            os.remove(os.path.join(blog_dir, name))

    for art in articles:
        same_cat = [a for a in articles if a["slug"] != art["slug"] and a["category"] == art["category"]]
        other_cat = [a for a in articles if a["slug"] != art["slug"] and a["category"] != art["category"]]
        related = (same_cat + other_cat)[:3]
        with open(os.path.join(blog_dir, f"{art['slug']}.html"), "w", encoding="utf-8") as f:
            f.write(render_article_page(art, related))

    with open(os.path.join(blog_dir, "index.html"), "w", encoding="utf-8") as f:
        f.write(render_blog_index(articles))

    with open(os.path.join(args.out, "sitemap.xml"), "w", encoding="utf-8") as f:
        f.write(render_sitemap(articles))

    with open(os.path.join(args.out, "robots.txt"), "w", encoding="utf-8") as f:
        f.write(f"User-agent: *\nAllow: /\n\nSitemap: {SITE_URL}/sitemap.xml\n")

    print(f"Đã xuất {len(articles)} bài viết vào {blog_dir}/, kèm blog/index.html, sitemap.xml và robots.txt.")


if __name__ == "__main__":
    main()