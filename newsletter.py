"""뉴스레터 '미간사이' 글 읽기: content/newsletter/*.md → 글 목록과 본문 HTML.

글 한 편 = 마크다운 파일 하나(맨 위 --- 머리글 + 본문). 파이썬 표준 라이브러리만 씁니다.
지원: 제목(#~####), 문단, **굵게**, *기울임*, `코드`, [링크](주소), 이미지(![설명](주소 "캡션")),
인용(>), 목록(-, 1.), 구분선(---), 각주([^1] 와 [^1]: 내용), 줄 끝 공백 둘 또는 \\ 는 줄바꿈.
줄이 '<'로 시작하는 HTML 덩어리는 그대로 통과시킵니다(글마다 따로 꾸밀 때 씁니다).
"""
import re
from html import escape
from pathlib import Path

CONTENT = Path(__file__).parent / "content" / "newsletter"


def _e(t):
    return escape(str(t), quote=True)


def parse_front(text):
    """--- 로 둘러싼 머리글(키: 값)과 본문을 나눕니다."""
    m = re.match(r"\ufeff?---\s*\n(.*?)\n---\s*\n?(.*)\Z", text, re.S)
    if not m:
        return {}, text
    meta = {}
    for line in m.group(1).splitlines():
        k, sep, v = line.partition(":")
        if sep:
            v = v.strip()
            if len(v) >= 2 and v[0] == v[-1] and v[0] in "\"'":
                v = v[1:-1].replace('\\"', '"')
            meta[k.strip()] = v
    return meta, m.group(2)


def _truthy(v):
    return str(v).strip().lower() in ("true", "y", "yes", "1", "예")


def _inline(t, notes):
    """인라인 서식. 먼저 이스케이프한 뒤 기호를 태그로 바꿉니다."""
    codes = []

    def keep(m):
        codes.append(f"<code>{_e(m.group(1))}</code>")
        return f"\x00{len(codes) - 1}\x00"

    t = re.sub(r"`([^`]+)`", keep, t)
    t = _e(t)
    t = re.sub(r"!\[([^\]]*)\]\(([^)\s]+)(?:\s+&quot;(.*?)&quot;)?\)", lambda m: f'<img src="{m.group(2)}" alt="{m.group(1)}" loading="lazy">', t)
    t = re.sub(r"\[([^\]]+)\]\(([^)\s]+)\)", lambda m: f'<a href="{m.group(2)}"{"" if m.group(2).startswith(("/", "#")) else " target=\"_blank\" rel=\"noopener\""}>{m.group(1)}</a>', t)

    def fn(m):
        key = m.group(1)
        if key not in notes["order"]:
            notes["order"].append(key)
        n = notes["order"].index(key) + 1
        return f'<sup class="fnref" id="fnref-{n}"><a href="#fn-{n}" aria-label="각주 {n}">{n}</a></sup>'

    t = re.sub(r"\[\^([^\]\s]+)\]", fn, t)
    t = re.sub(r"\*\*(.+?)\*\*", r"<strong>\1</strong>", t)
    t = re.sub(r"(?<![\w*])\*(?!\s)(.+?)(?<!\s)\*(?![\w*])", r"<em>\1</em>", t)
    t = re.sub(r"(?<!\w)_(?!\s)(.+?)(?<!\s)_(?!\w)", r"<em>\1</em>", t)
    t = re.sub(r"(?: {2,}|\\)\n", "<br>\n", t)
    return re.sub(r"\x00(\d+)\x00", lambda m: codes[int(m.group(1))], t)


def render_markdown(md):
    md = md.replace("\r\n", "\n").replace("\r", "\n")
    # 각주 정의를 먼저 떼어 냅니다
    defs = {}

    def grab(m):
        defs[m.group(1)] = m.group(2).strip()
        return ""

    md = re.sub(r"^\[\^([^\]\s]+)\]:[ \t]*(.*(?:\n(?: {2,}|\t).*)*)\n?", grab, md, flags=re.M)
    notes = {"order": []}
    lines = md.split("\n")
    out, i = [], 0
    while i < len(lines):
        ln = lines[i]
        if not ln.strip():
            i += 1
            continue
        if ln.lstrip().startswith("<") and re.match(r"\s*</?[a-zA-Z!]", ln):
            block = []
            while i < len(lines) and lines[i].strip():
                block.append(lines[i])
                i += 1
            out.append("\n".join(block))
            continue
        m = re.match(r"(#{1,4})\s+(.*)", ln)
        if m:
            lvl = min(len(m.group(1)) + 1, 5)   # 글 제목이 h1이라 본문 # 는 h2부터
            out.append(f"<h{lvl}>{_inline(m.group(2).strip(), notes)}</h{lvl}>")
            i += 1
            continue
        if re.fullmatch(r"\s*([-*_])\s*(\1\s*){2,}", ln):
            out.append("<hr>")
            i += 1
            continue
        m = re.fullmatch(r"\s*!\[([^\]]*)\]\(([^)\s]+)(?:\s+\"(.*?)\")?\)\s*", ln)
        if m:
            cap = f"<figcaption>{_inline(m.group(3), notes)}</figcaption>" if m.group(3) else ""
            out.append(f'<figure><img src="{_e(m.group(2))}" alt="{_e(m.group(1))}" loading="lazy">{cap}</figure>')
            i += 1
            continue
        if ln.lstrip().startswith(">"):
            q = []
            while i < len(lines) and lines[i].lstrip().startswith(">"):
                q.append(re.sub(r"^\s*>\s?", "", lines[i]))
                i += 1
            inner = render_markdown("\n".join(q))
            out.append(f"<blockquote>{inner}</blockquote>")
            continue
        m = re.match(r"\s*([-*+]|\d+\.)\s+", ln)
        if m:
            ordered = m.group(1)[0].isdigit()
            items = []
            while i < len(lines) and re.match(r"\s*([-*+]|\d+\.)\s+", lines[i]):
                items.append(_inline(re.sub(r"^\s*([-*+]|\d+\.)\s+", "", lines[i]), notes))
                i += 1
            tag = "ol" if ordered else "ul"
            out.append(f"<{tag}>" + "".join(f"<li>{x}</li>" for x in items) + f"</{tag}>")
            continue
        para = []
        while i < len(lines) and lines[i].strip() and not re.match(r"\s*(#{1,4}\s|>|!\[.*\]\(.*\)\s*$|([-*+]|\d+\.)\s)", lines[i]):
            para.append(lines[i])
            i += 1
        out.append(f"<p>{_inline(chr(10).join(para), notes)}</p>")
    html = "\n".join(out)
    if notes["order"]:
        lis = []
        for n, key in enumerate(notes["order"], 1):
            body = _inline(defs.get(key, ""), {"order": []})
            lis.append(f'<li id="fn-{n}">{body} <a class="fnback" href="#fnref-{n}" aria-label="본문으로 돌아가기">↩</a></li>')
        html += f'\n<section class="footnotes" aria-label="각주"><ol>{"".join(lis)}</ol></section>'
    return html


def load_posts(root=CONTENT):
    """게재(published)된 글만, 발행일이 늦은 순으로. 머리글: title, date(YYYY-MM-DD), summary, stibee, published, image, slug."""
    posts = []
    if not root.exists():
        return posts
    for f in sorted(root.glob("*.md")):
        meta, body = parse_front(f.read_text(encoding="utf-8"))
        if not meta.get("title") or not _truthy(meta.get("published", "false")):
            continue
        slug = re.sub(r"[^a-z0-9-]+", "-", (meta.get("slug") or re.sub(r"^\d{4}-\d{2}-\d{2}-?", "", f.stem)).lower()).strip("-") or f.stem
        posts.append({
            "title": meta["title"], "date": meta.get("date", ""), "summary": meta.get("summary", ""),
            "stibee": meta.get("stibee", ""), "image": meta.get("image", ""), "slug": slug,
            "html": render_markdown(body),
        })
    posts.sort(key=lambda p: p["date"], reverse=True)
    return posts
