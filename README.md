# Mộc 1650 Roastery & Farm (`moc1650.com`)

Trọn bộ mã nguồn web tĩnh + tự động xuất bài viết chuẩn SEO từ Google Sheets (`BaiViet`) lên GitHub & Cloudflare Pages.

## Cấu trúc thư mục
- `index.html` — Trang chủ Mộc 1650 đã tối ưu Meta SEO, Canonical, Open Graph, Twitter Card & Schema JSON-LD (`WebSite` + `CafeOrCoffeeShop` + `FAQPage`).
- `blog/*.html` — Toàn bộ 31 bài viết tĩnh chuẩn SEO (Schema `Article` + `BreadcrumbList` + bài viết liên quan).
- `blog/index.html` — Trang mục lục toàn bộ bài viết.
- `sitemap.xml` & `robots.txt` — Tự động cập nhật theo tab `BaiViet`.
- `build_blog.py` — Script đọc Google Sheet `BaiViet` và xuất toàn bộ file HTML + sitemap.
- `.github/workflows/build-blog.yml` — Workflow GitHub Actions tự động chạy **06:00 sáng mỗi ngày (giờ VN)** hoặc khi bấm **Run workflow**.

## Cách triển khai nhanh (3 bước)
1. **Upload lên GitHub (`moc1650-web`)**: Giải nén file ZIP này và upload toàn bộ file/thư mục bên trong (nhớ giữ cả thư mục ẩn `.github/`).
2. **Kết nối Cloudflare Pages**: Vào Cloudflare Dashboard → *Workers & Pages* → *Create* → *Pages* → *Connect to Git* → chọn repo `moc1650-web` → để trống Build command & Output directory (hoặc `/`) → Deploy → gắn domain `moc1650.com`.
3. **Khai báo Search Console**: Vào mục **Sơ đồ trang web** trên Google Search Console và gửi `https://moc1650.com/sitemap.xml`.
