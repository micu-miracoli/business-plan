#!/usr/bin/env python3
"""Turn plan.md into a print-ready HTML file (and a PDF if Chrome, Chromium or Edge is installed).

  render_plan.py plan.md --summary out/summary.json --out out [--pdf] [--draft]

plan.md is Markdown with a front-matter block (title, subtitle, author, date, confidentiality, lang, page).
  {{year1.revenue}}, {{table.annual}}, {{chart.cash}}   figures from the model (summary.json)
  [S1]                                                  a citation; define it in the last section as
                                                        [S1]: Publisher, title, date. https://... (accessed 2027-01-05)
The render stops on unknown figures, placeholders and undefined citations unless --draft is given.
"""
import argparse
import html
import json
import re
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

HYPE = (r"\b(revolutionary|game.?chang\w+|world.?class|cutting.?edge|best.in.class|disrupt\w*|paradigm|unparalleled|next.generation|"
        r"no (?:real |direct )?compet\w+|huge market|guaranteed|conservative(?:ly)? estimate\w*|only need 1%|just 1%)\b")
PLACEHOLDER = r"\b(TBD|TBC|TODO|XXX+|lorem ipsum)\b|\[(?:insert|add|your|company|name|date)[^\]]*\]"

CSS = """
@page { size: PAGE; margin: 20mm 18mm 20mm; @bottom-right { content: counter(page); font: 9pt sans-serif; color: #666 } }
* { box-sizing: border-box }
body { font: 10.5pt/1.5 Charter, Georgia, 'Times New Roman', serif; color: #1c1c1c; max-width: 174mm; margin: 0 auto; padding: 24px 16px }
h1, h2, h3, h4, th, .cover, nav, caption { font-family: 'Avenir Next', 'Segoe UI', Helvetica, Arial, sans-serif }
h1 { font-size: 19pt; line-height: 1.2; margin: 30pt 0 8pt; color: #1f3a5f; break-after: avoid }
h2 { font-size: 13pt; margin: 18pt 0 5pt; break-after: avoid } h3, h4 { font-size: 11pt; margin: 12pt 0 3pt; break-after: avoid }
p, ul, ol { margin: 0 0 8pt } li { margin-bottom: 3pt } p, li { orphans: 3; widows: 3 }
a { color: #1f5fa8; overflow-wrap: anywhere } sup a { text-decoration: none; font-family: sans-serif; font-size: 7.5pt }
.wide { overflow-x: auto; margin: 8pt 0 12pt; break-inside: avoid } .wide.long { break-inside: auto }
table { border-collapse: collapse; width: 100%; font: 8.8pt/1.35 'Avenir Next', 'Segoe UI', Helvetica, Arial, sans-serif; font-variant-numeric: tabular-nums }
th, td { padding: 4pt 6pt; border-bottom: .5pt solid #ccc; text-align: left; vertical-align: top } th { border-bottom: 1pt solid #1f3a5f }
.r { text-align: right; white-space: nowrap } tr { break-inside: avoid } thead { display: table-header-group }
.dense table { font-size: 6.6pt } .dense th, .dense td { padding: 3pt 2pt }
blockquote { margin: 10pt 0; padding: 8pt 12pt; background: #f2f5f9; break-inside: avoid } blockquote p:last-child { margin: 0 }
figure { margin: 10pt 0; break-inside: avoid } svg { width: 100%; height: auto } code { font-size: 9pt }
.cover { min-height: 235mm; display: flex; flex-direction: column; justify-content: center; break-after: page }
.cover h1 { font-size: 32pt; margin: 0 0 8pt } .cover .sub { font-size: 14pt; color: #444 } .cover .meta { margin-top: 40pt; color: #555 }
nav { break-after: page } nav ol { list-style: none; padding: 0 } nav li { padding: 4pt 0; border-bottom: .5pt solid #ddd } nav a { color: inherit; text-decoration: none }
.draft { background: #fff3cd; padding: 6pt 10pt; font-family: sans-serif; font-size: 9pt } .sources p { font-size: 8.8pt; margin-bottom: 4pt }
@media print { body { padding: 0; max-width: none } }
"""


def front_matter(text):
    m = re.match(r"---\n(.*?)\n---\n", text, re.S)
    meta = {}
    if m:
        for ln in m[1].splitlines():
            k, sep, v = ln.partition(":")
            if sep:
                meta[k.strip().lower()] = v.strip().strip("\"'")
        text = text[m.end():]
    return meta, text


def inline(s, sources):
    codes = []

    def stash(x):
        codes.append(x)
        return f"\x00{len(codes)-1}\x00"
    s = re.sub(r"`([^`]+)`", lambda m: stash(f"<code>{html.escape(m[1])}</code>"), s)
    s = html.escape(s)

    def link(m):
        url = m[2]
        return stash(f'<a href="{url}">') + m[1] + stash("</a>") if re.match(r"(https?://|mailto:|#)", url) else m[1]
    s = re.sub(r"\[([^\]]+)\]\(([^)\s]+)\)", link, s)
    s = re.sub(r"https?://[^\s<>\x00]+[^\s<>\x00.,;:)]", lambda m: stash(f'<a href="{m[0]}">{m[0]}</a>'), s)
    s = re.sub(r"\[(S\d+)\]", lambda m: f'<sup><a href="#{m[1]}">[{m[1][1:]}]</a></sup>' if m[1] in sources else m[0], s)
    s = re.sub(r"\*\*(.+?)\*\*", r"<strong>\1</strong>", s)
    s = re.sub(r"(?<![\w*])\*([^*\s][^*]*?)\*(?![\w*])", r"<em>\1</em>", s)
    while "\x00" in s:
        s = re.sub(r"\x00(\d+)\x00", lambda m: codes[int(m[1])], s)
    return s


def cells(row):
    return [c.strip().replace("\\|", "|") for c in re.split(r"(?<!\\)\|", row.strip().strip("|"))]


def to_html(md, sources, charts):
    out, toc, para, ids = [], [], [], {}
    lines = md.split("\n")
    i = 0
    inl = lambda s: inline(s, sources)

    def flush():
        if para:
            out.append("<p>" + inl(" ".join(para)) + "</p>")
            para.clear()
    item = re.compile(r"^(\s*)([-*]|\d+[.)])\s+(.*)")
    while i < len(lines):
        ln = lines[i]
        t = ln.strip()
        h = re.match(r"(#{1,4})\s+(.*)", ln)
        if not t:
            flush()
        elif t in charts:
            flush()
            out.append(f"<figure>{charts[t]}</figure>")
        elif h:
            flush()
            slug = re.sub(r"[^\w]+", "-", h[2].lower()).strip("-") or "section"
            ids[slug] = ids.get(slug, 0) + 1
            slug += f"-{ids[slug]}" if ids[slug] > 1 else ""
            n = len(h[1])
            if n == 1:
                toc.append((slug, h[2]))
            out.append(f'<h{n} id="{slug}">{inl(h[2])}</h{n}>')
        elif t.startswith("|") and i + 1 < len(lines) and re.match(r"^\s*\|?[\s:|-]*-[\s:|-]*$", lines[i + 1]):
            flush()
            head, align = cells(ln), [c.endswith(":") for c in cells(lines[i + 1])]
            i += 2
            rows = []
            while i < len(lines) and lines[i].strip().startswith("|"):
                rows.append(cells(lines[i]))
                i += 1
            # A column is right-aligned only if it is mostly figures.
            def figures(k):
                full = [r[k] for r in rows if k < len(r) and r[k]]
                return full and sum(bool(re.match(r"\**-?(?:[^\w\s[]|[A-Z]{3} )?\d|n/a$", c)) for c in full) >= len(full) / 2
            num = [k < len(align) and align[k] and figures(k) for k in range(len(head))]
            cls = lambda k: ' class="r"' if k < len(num) and num[k] else ""
            kind = "wide" + (" dense" if len(head) > 9 else "") + (" long" if len(rows) > 14 else "")
            out.append(f'<div class="{kind}"><table><thead><tr>' + "".join(f"<th{cls(k)}>{inl(c)}</th>" for k, c in enumerate(head)) + "</tr></thead><tbody>"
                       + "".join("<tr>" + "".join(f"<td{cls(k)}>{inl(c)}</td>" for k, c in enumerate(r)) + "</tr>" for r in rows) + "</tbody></table></div>")
            continue
        elif t.startswith(">"):
            flush()
            q = []
            while i < len(lines) and lines[i].strip().startswith(">"):
                q.append(re.sub(r"^\s*>\s?", "", lines[i]))
                i += 1
            out.append("<blockquote>" + to_html("\n".join(q), sources, charts)[0] + "</blockquote>")
            continue
        elif item.match(ln):
            flush()
            stack = []
            while i < len(lines):
                m = item.match(lines[i])
                if m:
                    ind, tag = len(m[1].expandtabs(4)), "ol" if m[2][0].isdigit() else "ul"
                    while stack and ind < stack[-1][0]:
                        out.append(f"</li></{stack.pop()[1]}>")
                    if stack and ind < stack[-1][0] + 2:
                        out.append("</li>")
                    else:
                        out.append(f"<{tag}>")
                        stack.append((ind, tag))
                    out.append("<li>" + inl(m[3]))
                elif lines[i].strip() and lines[i].startswith(" "):
                    out.append(" " + inl(lines[i].strip()))
                else:
                    break
                i += 1
            while stack:
                out.append(f"</li></{stack.pop()[1]}>")
            continue
        elif re.fullmatch(r"-{3,}|\*{3,}", t):
            flush()
        else:
            para.append(t)
        i += 1
    flush()
    return "\n".join(out), toc


def lint(raw, summary, sources):
    errors, warns = [], []
    for k in sorted(set(re.findall(r"\{\{\s*([^}]+?)\s*\}\}", raw))):
        if k not in summary:
            near = [s for s in summary if s.split(".")[-1] == k.split(".")[-1]][:4]
            errors.append(f"unknown figure {{{{{k}}}}}" + (f" (did you mean {', '.join(near)}?)" if near else ""))
    body = re.sub(r"(?m)^\[S\d+\]:.*$", "", raw)
    used = set(re.findall(r"\[(S\d+)\]", body))
    if "{{table.assumptions}}" in raw:
        used |= set(re.findall(r"\[(S\d+)\]", summary.get("table.assumptions", "")))
    errors += [f"[{s}] is cited but not defined" for s in sorted(used - set(sources))]
    warns += [f"[{s}] is defined but never cited" for s in sorted(set(sources) - used)]
    warns += [f"[{s}] has no link: say where it can be checked" for s, v in sources.items() if "http" not in v and not re.search(r"quote|invoice|interview|count|contract|survey|own ", v, re.I)]
    section = ""
    for n, ln in enumerate(body.split("\n"), 1):
        if re.match(r"#{1,2}\s", ln):
            section = ln.lower()
        for m in re.finditer(PLACEHOLDER, ln, re.I):
            errors.append(f"line {n}: placeholder {m[0]!r}")
        for m in re.finditer(HYPE, ln, re.I):
            warns.append(f"line {n}: {m[0]!r} will make a careful reader doubt you; give the evidence instead")
        if re.search(r"market|compet|customer|industry|mercado|cliente", section) and "[S" not in ln and "{{" not in ln and not ln.startswith(("#", "|")):
            if re.search(r"\d+(?:[.,]\d+)?\s?%|[€$£]\s?\d|\b\d[\d.,]*\s?(?:million|billion|bn|m\b|k\b)", ln):
                warns.append(f"line {n}: a market figure without a source: {ln.strip()[:80]}")
        if re.search(r"financ|funding", section) and "{{" not in ln and "[S" not in ln and re.search(r"[€$£]\s?\d", ln) and not ln.startswith("|"):
            warns.append(f"line {n}: a typed-in amount; use a {{{{figure}}}} so it follows the model: {ln.strip()[:70]}")
    return errors, warns


def browser():
    for p in ("/Applications/Google Chrome.app/Contents/MacOS/Google Chrome", "/Applications/Chromium.app/Contents/MacOS/Chromium",
              "/Applications/Microsoft Edge.app/Contents/MacOS/Microsoft Edge", r"C:\Program Files\Google\Chrome\Application\chrome.exe",
              r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe"):
        if Path(p).exists():
            return p
    return next((w for n in ("google-chrome", "chromium", "chromium-browser", "chrome", "msedge") if (w := shutil.which(n))), None)


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("plan")
    ap.add_argument("--summary")
    ap.add_argument("--out", default="out")
    ap.add_argument("--pdf", action="store_true")
    ap.add_argument("--draft", action="store_true", help="render despite errors, with a visible draft notice")
    o = ap.parse_args(argv)
    raw = Path(o.plan).read_text(encoding="utf-8").replace("\r\n", "\n")
    summary = json.loads(Path(o.summary).read_text(encoding="utf-8")) if o.summary else {}
    meta, text = front_matter(raw)
    sources = dict(re.findall(r"(?m)^\[(S\d+)\]:\s*(.+)$", text))
    errors, warns = lint(text, summary, sources)
    for e in errors:
        print("ERROR", e)
    for w in warns:
        print("WARN ", w)
    if errors and not o.draft:
        print("Not rendered. Fix the errors, or use --draft.")
        return 1
    charts = {}

    def fill(m):
        k = m[1]
        v = summary.get(k)
        if v is None:
            return f"**[missing: {k}]**"
        if k.startswith("chart."):
            charts[f"@@{k}@@"] = v
            return f"\n\n@@{k}@@\n\n"
        return f"\n\n{v}\n\n" if k.startswith("table.") else v
    text = re.sub(r"\{\{\s*([^}]+?)\s*\}\}", fill, text)
    text = re.sub(r"(?m)^\[S\d+\]:.*\n?", "", text)
    body, toc = to_html(text, sources, charts)
    refs = "".join(f'<p id="{s}">[{s[1:]}] {inline(v, {})}</p>' for s, v in sorted(sources.items(), key=lambda x: int(x[0][1:])))
    e = html.escape
    title = e(meta.get("title", Path(o.plan).stem))
    rest = " &middot; ".join(e(meta[k]) for k in ("author", "date") if meta.get(k))
    page = {"letter": "letter"}.get(meta.get("page", "").lower(), "A4")
    contents = meta.get("contents", "Contents")
    doc = (f'<!DOCTYPE html><html lang="{e(meta.get("lang", "en"))}"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width, initial-scale=1">'
           f'<title>{title}</title><style>{CSS.replace("PAGE", page)}</style></head><body>'
           f'<div class="cover"><h1>{title}</h1><div class="sub">{e(meta.get("subtitle", ""))}</div><div class="meta">{rest}<br>{e(meta.get("confidentiality", ""))}</div></div>'
           + (f'<p class="draft">Draft: {len(errors)} problem(s) are not resolved yet.</p>' if errors else "")
           + (f'<nav><h1>{e(contents)}</h1><ol>' + "".join(f'<li><a href="#{s}">{inline(t, {})}</a></li>' for s, t in toc) + "</ol></nav>" if len(toc) > 4 else "")
           + body + (f'<div class="sources">{refs}</div>' if refs else "") + "</body></html>")
    out = Path(o.out)
    out.mkdir(parents=True, exist_ok=True)
    f = out / "business-plan.html"
    f.write_text(doc, encoding="utf-8")
    print(f"Wrote {f}")
    if o.pdf:
        b, pdf = browser(), out / "business-plan.pdf"
        if not b:
            print("No Chrome, Chromium or Edge found: open the HTML file and print it to PDF.")
            return 0
        pdf.unlink(missing_ok=True)
        with tempfile.TemporaryDirectory(ignore_cleanup_errors=True) as prof:
            try:
                subprocess.run([b, "--headless", "--disable-gpu", "--no-pdf-header-footer", f"--user-data-dir={prof}", f"--print-to-pdf={pdf.resolve()}",
                                f.resolve().as_uri()], capture_output=True, timeout=90)
            except subprocess.TimeoutExpired:
                pass
        print(f"Wrote {pdf}" if pdf.exists() else "The browser did not produce a PDF: open the HTML file and print it.")
    return 0


if __name__ == "__main__":
    sys.exit(main())
