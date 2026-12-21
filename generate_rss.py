#!/usr/bin/env python3
"""Generate RSS/Atom feeds and old-URL redirects for the Jekyll blog.

The blog lives in ``jekyll-blog/_posts/`` and is served at
https://indexbox.com/blog/. This script (run by the deploy workflow after
the MyST build) writes ``rss.xml`` / ``atom.xml`` at the site root pointing
at the Jekyll posts, redirect pages for the old MyST blog URLs
(``/posts/<slug>``) into ``_build/html/posts/<slug>/``, and copies of the
sandbox country/pokemon list pages into ``_build/html/sandbox/``.

Usage: python generate_rss.py
"""

from __future__ import annotations

import re
import shutil
from datetime import date as date_cls, datetime, time, timezone
from email.utils import format_datetime
from pathlib import Path
from xml.sax.saxutils import escape

import yaml

SITE_URL = "https://indexbox.com"
SITE_TITLE = "indexbox.com Blog"
SITE_SUBTITLE = "Notes on indexing, dictionaries, languages, and the indexbox.com project."
AUTHOR = {"name": "Charlih"}
LANGUAGE = "en"

FRONTMATTER_RE = re.compile(r"^---\s*\n(.*?)\n---\s*\n(.*)$", re.DOTALL)
FILENAME_RE = re.compile(r"^(\d{4})-(\d{2})-(\d{2})-(.+)\.md$")


def parse_post(path: Path) -> dict | None:
    match_name = FILENAME_RE.match(path.name)
    if not match_name:
        return None
    year, month, day, slug = match_name.groups()
    text = path.read_text(encoding="utf-8")
    match = FRONTMATTER_RE.match(text)
    meta = (yaml.safe_load(match.group(1)) or {}) if match else {}
    date = meta.get("date") or date_cls(int(year), int(month), int(day))
    if isinstance(date, str):
        date = datetime.fromisoformat(date)
    if isinstance(date, datetime):
        if date.tzinfo is None:
            date = date.replace(tzinfo=timezone.utc)
    elif isinstance(date, date_cls):
        date = datetime.combine(date, time.min, tzinfo=timezone.utc)
    url = f"{SITE_URL}/blog/{year}/{month}/{slug}/"
    return {
        "title": meta.get("title", slug),
        "date": date,
        "slug": slug,
        "url": url,
        "description": meta.get("description", ""),
        "tags": meta.get("tags", []) or [],
        "author": meta.get("author", AUTHOR["name"]),
    }


def rss_xml(posts: list[dict]) -> str:
    items = "\n".join(
        f"""    <item>
      <title>{escape(str(p['title']))}</title>
      <link>{p['url']}</link>
      <guid isPermaLink="true">{p['url']}</guid>
      <pubDate>{format_datetime(p['date'])}</pubDate>
      <description>{escape(str(p['description']))}</description>
    </item>"""
        for p in posts
    )
    return f"""<?xml version="1.0" encoding="UTF-8"?>
<rss version="2.0">
  <channel>
    <title>{escape(SITE_TITLE)}</title>
    <link>{SITE_URL}/blog/</link>
    <description>{escape(SITE_SUBTITLE)}</description>
    <language>{LANGUAGE}</language>
{items}
  </channel>
</rss>
"""


def atom_xml(posts: list[dict]) -> str:
    updated = format_datetime(posts[0]["date"]) if posts else ""
    entries = "\n".join(
        f"""  <entry>
    <title>{escape(str(p['title']))}</title>
    <link href="{p['url']}"/>
    <id>{p['url']}</id>
    <updated>{p['date'].isoformat()}</updated>
    <summary>{escape(str(p['description']))}</summary>
    <author><name>{escape(str(p['author']))}</name></author>
  </entry>"""
        for p in posts
    )
    return f"""<?xml version="1.0" encoding="UTF-8"?>
<feed xmlns="http://www.w3.org/2005/Atom">
  <title>{escape(SITE_TITLE)}</title>
  <link href="{SITE_URL}/blog/"/>
  <link rel="self" href="{SITE_URL}/atom.xml"/>
  <id>{SITE_URL}/blog/</id>
  <updated>{posts[0]['date'].isoformat() if posts else ''}</updated>
{entries}
</feed>
"""


def write_redirects(root: Path, posts: list[dict]) -> None:
    """Redirect old MyST /posts/<slug> URLs to their Jekyll post URLs."""
    build_html = root / "_build" / "html"
    if not build_html.exists():
        return
    by_slug = {p["slug"]: p for p in posts}
    old_dir = root / "posts"
    if not old_dir.exists():
        return
    for old in old_dir.glob("*.md"):
        post = by_slug.get(old.stem)
        if not post:
            continue
        target = build_html / "posts" / old.stem / "index.html"
        target.parent.mkdir(parents=True, exist_ok=True)
        target.write_text(
            "<!DOCTYPE html><html><head>"
            f'<meta http-equiv="refresh" content="0; url={post["url"]}">'
            f'<link rel="canonical" href="{post["url"]}">'
            f'</head><body><a href="{post["url"]}">Moved</a></body></html>\n',
            encoding="utf-8",
        )
        print(f"Redirect /posts/{old.stem} -> {post['url']}")


def copy_sandbox_lists(root: Path) -> None:
    """Copy sandbox list pages linked from blog posts into the built site.

    MyST does not copy ``sandbox/c/country.html`` / ``sandbox/p/pokemon.html``
    into ``_build/html/`` (verified live 2026-12-18: both 404'd), so this
    deploy step does it. Keep this when replacing the feed logic — dropping
    it breaks the World Countries / Pokemon Go "open the list" links again.
    """
    build_html = root / "_build" / "html"
    if not build_html.exists():
        return
    for rel in ("sandbox/c/country.html", "sandbox/p/pokemon.html"):
        src = root / rel
        if src.exists():
            dst = build_html / rel
            dst.parent.mkdir(parents=True, exist_ok=True)
            shutil.copy(src, dst)
            print(f"Copied {rel} into {build_html}.")


def fix_sitemap_and_robots(root: Path) -> None:
    """Replace MyST's http://pre.render placeholder in sitemap/robots.

    The static MyST build does not know the public origin, so the live
    sitemap.xml lists every page under http://pre.render and robots.txt
    points crawlers at http://pre.render/sitemap.xml (verified live
    2026-12-20). Rewrite both to https://indexbox.com and advertise the
    Jekyll blog sitemap alongside the main one.
    """
    build_html = root / "_build" / "html"
    if not build_html.exists():
        return
    sitemap = build_html / "sitemap.xml"
    if sitemap.exists():
        text = sitemap.read_text(encoding="utf-8")
        fixed = text.replace("http://pre.render", "https://indexbox.com")
        if fixed != text:
            sitemap.write_text(fixed, encoding="utf-8")
            print("Rewrote pre.render URLs in sitemap.xml.")
    robots = build_html / "robots.txt"
    if robots.exists():
        lines = [ln for ln in robots.read_text(encoding="utf-8").splitlines()
                 if not ln.lower().startswith("sitemap:")]
        lines += ["Sitemap: https://indexbox.com/sitemap.xml",
                  "Sitemap: https://indexbox.com/blog/sitemap.xml"]
        robots.write_text("\n".join(lines) + "\n", encoding="utf-8")
        print("Rewrote Sitemap lines in robots.txt.")


def fix_page_metadata(root: Path) -> None:
    """Give MyST pages canonical/og:url and absolute og:image URLs.

    The static MyST build does not know the public origin (same root cause
    as the sitemap pre.render placeholder, verified live 2026-12-20): pages
    embed "domain": "http://pre.render", carry no canonical link or og:url,
    and og:image is root-relative, which social scrapers reject. The Jekyll
    blog already emits all of these correctly, so skip blog/ (and the
    /posts/ redirects, which carry their own canonical).
    """
    build_html = root / "_build" / "html"
    if not build_html.exists():
        return
    changed = 0
    for page in build_html.rglob("*.html"):
        rel = page.relative_to(build_html)
        if rel.parts[0] in ("blog", "posts") or rel.name == "404.html":
            continue
        text = page.read_text(encoding="utf-8", errors="replace")
        if "</head>" not in text:
            continue
        fixed = text.replace("http://pre.render", SITE_URL)
        # Absolute og:image (scrapers require a full URL).
        fixed = re.sub(
            r'(<meta property="og:image" content=")(/[^"]*)(")',
            lambda m: m.group(1) + SITE_URL + m.group(2) + m.group(3),
            fixed,
        )
        if 'rel="canonical"' not in fixed:
            if rel.name == "index.html":
                url_path = "/" + "/".join(rel.parts[:-1])
                url_path = url_path.rstrip("/") + "/"
            else:
                url_path = "/" + "/".join(rel.parts)
            canonical = SITE_URL + url_path
            tags = f'<link rel="canonical" href="{canonical}"/>'
            if 'property="og:url"' not in fixed:
                tags += f'<meta property="og:url" content="{canonical}"/>'
            fixed = fixed.replace("</head>", tags + "</head>", 1)
        if fixed != text:
            page.write_text(fixed, encoding="utf-8")
            changed += 1
    if changed:
        print(f"Fixed canonical/og metadata on {changed} pages.")


def main() -> None:
    root = Path(__file__).parent
    copy_sandbox_lists(root)
    fix_sitemap_and_robots(root)
    fix_page_metadata(root)
    posts_dir = root / "jekyll-blog" / "_posts"
    posts = [p for p in (parse_post(f) for f in posts_dir.glob("*.md")) if p]
    posts.sort(key=lambda p: p["date"], reverse=True)
    if not posts:
        print("No blog posts found; skipping RSS generation.")
        return

    rss_path = root / "rss.xml"
    atom_path = root / "atom.xml"
    rss_path.write_text(rss_xml(posts), encoding="utf-8")
    atom_path.write_text(atom_xml(posts), encoding="utf-8")
    print(f"Wrote {rss_path} and {atom_path} ({len(posts)} posts).")

    build_html = root / "_build" / "html"
    if build_html.exists():
        shutil.copy(rss_path, build_html / "rss.xml")
        shutil.copy(atom_path, build_html / "atom.xml")
        print(f"Copied feeds into {build_html}.")
    write_redirects(root, posts)


if __name__ == "__main__":
    main()
