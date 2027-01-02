#!/usr/bin/env python3
"""미간프레스 사이트 생성기.

구글 시트 '미간프레스 웹사이트 데이터'를 읽어 dist/ 에 정적 HTML을 만듭니다.
파이썬 표준 라이브러리만 사용하므로 따로 설치할 것이 없습니다.

    python3 build.py                     # 구글 시트에서 읽기
    python3 build.py --local data/x.xlsx # 내려받은 xlsx 파일로 시험하기
"""
import base64
import hashlib
import json
import mimetypes
import os
import re
import shutil
import sys
import urllib.request
from html import escape
from pathlib import Path

from newsletter import load_posts
from sheet import fetch_xlsx, read_workbook, records, serial_to_date, serial_to_month

ROOT = Path(__file__).parent
STATIC = ROOT / "static"
DIST = ROOT / "dist"
SITE_URL = "https://miganpress.com"
SHEET_ID = os.environ.get("SHEET_ID", "1vugkuTH8tv8SSRp1M2wqYNPN3juU9Jelspewtxh1Bnk")   # 미간 계정(migan@miganpress.com)의 시트

# 시트 '사이트 정보' 탭의 항목 이름 → 코드에서 쓰는 이름
SITE_KEYS = {
    "첫 화면 문장": "tagline",        # 검색·공유용 사이트 설명
    "소개 큰 문장": "about_heading",
    "소개 문단": "about_text",
    "영문 소개 문단": "en_text",
    "푸터 사업자 정보": "footer_ko",      # 칸 안에서 줄을 바꾸면 푸터에서도 줄이 바뀝니다
    "영문 푸터 사업자 정보": "footer_en",
    "대표 이름": "person_name",
    "대표 소개": "person_bio",
    "미간사이 구독 페이지": "newsletter_page",   # 스티비 구독 페이지 주소
    "미간사이 구독 폼 주소": "newsletter_form_action",   # 스티비 구독 폼 제출 주소(비우면 입력칸 없이 링크만)
    "미간사이 메뉴 이름": "nl_menu",
    "미간사이 제목": "nl_title",
    "미간사이 구독 제목": "nl_sub_title",
    "미간사이 구독 링크 문구": "nl_sub_link",
    "미간사이 이메일 칸 이름": "nl_email_label",
    "미간사이 동의 문구": "nl_agree",
    "미간사이 개인정보 안내 제목": "nl_privacy_title",
    "미간사이 개인정보 안내": "nl_privacy",
    "미간사이 신청 버튼": "nl_submit",
    "미간사이 더 최근 레터": "nl_newer",
    "미간사이 이전 레터": "nl_older",
    "미간사이 목록으로": "nl_to_list",
    "미간사이 스티비에서 보기": "nl_origin",
    "미간사이 소개": "newsletter_intro",   # 뉴스레터 목록 페이지 맨 위 한 줄
    "대표 링크": "person_links",     # 한 줄에 하나: 이름 | 주소
    "이메일": "email",
    "찾아오시는 길": "visit",
    "인스타그램": "instagram",
    "블루스카이": "bluesky",
    "트위터": "twitter",
    "X": "twitter",
}

# '출간 도서' 탭 머리글 → 코드에서 쓰는 이름
BOOK_KEYS = {
    "공개": "public", "번호": "no", "주소": "slug", "제목": "title", "부제": "subtitle",
    "지은이": "author", "옮긴이": "translator", "원서 제목": "original_title", "원제": "original_title",
    "원서 부제": "original_subtitle", "원서 저자": "original_author", "저자명 원문": "original_author", "출간 연월": "pub_date",
    "상태": "status", "표지": "cover", "한 줄 소개": "tagline", "태그라인": "tagline", "책 소개": "description",
    "짧은 소개": "short", "긴 소개": "description",
    "저자 소개": "author_bio", "지은이 소개": "author_bio",
    "역자 소개": "translator_bio", "옮긴이 소개": "translator_bio",
    "추천사": "praise", "추천의 말": "praise",
    "수상 내역": "awards", "수상/선정 내역": "awards", "수상·선정 내역": "awards", "수상": "awards", "수상 경력": "awards",
    "사양": "binding", "제본": "binding", "판형": "size", "판형과 사양": "size", "차례": "toc", "목차": "toc", "부가기호": "add_code", "정가": "price", "가격": "price", "면수": "pages", "쪽수": "pages", "ISBN": "isbn", "보도자료": "press_kit", "표지 파일": "cover_file", "고해상도 표지": "cover_file", "교보문고": "kyobo", "예스24": "yes24", "알라딘": "aladin",
}

# '편집한 책' 탭 머리글 → 코드에서 쓰는 이름
WORK_KEYS = {
    "공개": "public", "순서": "order", "제목": "title", "지은이": "author", "옮긴이": "translator",
    "출판사": "publisher", "출간 연도": "year", "표지": "cover", "메모": "note", "ISBN": "isbn", "분야": "category", "분류": "category",
}


def e(value):
    return escape(str(value or ""), quote=True)


def is_public(row):
    return str(row.get("public", "Y")).strip().upper() not in ("N", "NO", "아니오", "비공개")


def rename(row, keys):
    return {keys.get(k, k): v for k, v in row.items()}


# 제목 줄바꿈: 시트 제목에 "/"를 넣으면 그 자리에서 줄이 바뀝니다(예: 우리가 / 함께 읽는다면).
# 시트를 고치기 전까지 쓰는 임시 목록입니다. 시트에 "/"를 넣었다면 여기서 지워도 됩니다.
TITLE_BREAKS = {"우리가 함께 읽는다면": "우리가 / 함께 읽는다면"}


def load(local_path=None):
    data = Path(local_path).read_bytes() if local_path else fetch_xlsx(SHEET_ID)
    tabs = read_workbook(data)
    # '편집한 책' 탭은 '만든 책'으로 이름을 바꿔도 됩니다
    if "만든 책" in tabs and "편집한 책" not in tabs:
        tabs["편집한 책"] = tabs["만든 책"]
    for need in ("출간 도서", "편집한 책", "사이트 정보"):
        if need not in tabs:
            raise SystemExit(f"시트에 '{need}' 탭이 없습니다. 탭 이름을 확인하세요.")

    site = {}
    for row in tabs["사이트 정보"][1:]:
        # 내용은 B칸만 읽습니다. B칸을 비우고 다른 칸으로 옮기면 사이트에서 숨겨집니다
        if len(row) >= 2 and row[0].strip() in LINK_ROWS:
            # 링크 행은 행마다 하나: B칸 이름, C칸 주소(C칸이 비면 B칸의 '이름 | 주소'도 읽습니다)
            url = row[2].strip() if len(row) >= 3 else ""
            line = f"{row[1].strip()} | {url}" if url else row[1].strip()
            if line:
                key = LINK_ROWS[row[0].strip()]
                site[key] = (site.get(key, "") + "\n" + line).strip()
            continue
        if len(row) >= 2 and row[0].strip() in SITE_KEYS:
            site[SITE_KEYS[row[0].strip()]] = row[1].strip()

    books = []
    for row in records(tabs["출간 도서"]):
        b = rename(row, BOOK_KEYS)
        if not b.get("title") or not is_public(b):
            continue
        t = b["title"].strip()
        t = TITLE_BREAKS.get(t, t)
        b["title"] = re.sub(r"\s*/\s*", " ", t)
        b["title_html"] = "<br>".join(e(x.strip()) for x in t.split("/"))
        no = b.get("no", "")
        b["no"] = no.zfill(3) if no.isdigit() else no
        b["pub_date"] = serial_to_month(b.get("pub_date", ""))
        b["status"] = "published" if b.get("status", "").strip() == "출간" else "upcoming"
        slug = re.sub(r"[^a-z0-9-]+", "-", (b.get("slug") or "").lower()).strip("-")
        b["slug"] = slug or b["no"] or hashlib.md5(b["title"].encode()).hexdigest()[:8]
        books.append(b)
    books.sort(key=lambda b: str(b.get("no", "")))

    works = []
    for row in records(tabs["편집한 책"]):
        w = rename(row, WORK_KEYS)
        if w.get("title") and is_public(w):
            works.append(w)
    works.sort(key=lambda w: float(w["order"]) if re.fullmatch(r"\d+(\.\d+)?", w.get("order", "")) else 9999)
    # 시트 '미간사이' 탭(제목·발행일·한 줄 소개·스티비 주소·공개): 스티비 글로 바로 연결하는 목록
    for row in records(tabs.get("미간사이", [])):
        if not row.get("제목") or not row.get("스티비 주소", "").startswith("http") or not is_public({"public": row.get("공개", "")}):
            continue
        NEWSLETTER_LINKS.append({"title": row["제목"], "date": serial_to_date(row.get("발행일", "")), "summary": row.get("한 줄 소개", ""),
                                 "stibee": row["스티비 주소"], "slug": "", "html": "", "image": ""})
    return site, books, works, tabs.get("QR")


def drive_download_url(url):
    """구글 드라이브 공유 링크를 바로 내려받을 수 있는 주소로 바꿉니다."""
    m = re.search(r"/d/([A-Za-z0-9_-]{10,})", url) or re.search(r"[?&]id=([A-Za-z0-9_-]{10,})", url)
    if "drive.google.com" in url and m:
        return f"https://drive.google.com/uc?export=download&id={m.group(1)}"
    return url


def download_image(url, name):
    req = urllib.request.Request(url, headers={"User-Agent": "migan-site-build"})
    with urllib.request.urlopen(req, timeout=60) as res:
        ctype = res.headers.get_content_type()
        data = res.read()
    if not ctype.startswith("image/"):
        raise RuntimeError(f"이미지가 아닙니다 ({ctype}). 공유 설정을 확인하세요.")
    ext = mimetypes.guess_extension(ctype) or ".jpg"
    ext = ".jpg" if ext in (".jpe", ".jpeg") else ext
    out = DIST / "covers" / f"{name}{ext}"
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_bytes(data)
    return f"/covers/{out.name}"


def partial(name):
    return (ROOT / "partials" / name).read_text(encoding="utf-8").strip()


def data_json(name):
    path = ROOT / "data" / name
    return json.loads(path.read_text(encoding="utf-8")) if path.exists() else {}


LOGO_STATIC = partial("logo_static_svg.html")    # 머리 로고(모션 로고의 마지막 모양)
MOTION_JS = partial("logo_motion_js.html")
LOGO_HEADER = partial("logo_header_svg.html")    # 머리 로고(국문 세로형, 미간 빨강)
FOOTER_BAND = partial("footer_band.html")       # 푸터 로고 띠
BLINK_JS = partial("logo_blink_js.html")
# 스타일 파일이 바뀌면 주소 끝 ?v= 값도 바뀌어, 브라우저가 예전 파일을 쓰지 않습니다
# 구글 애널리틱스: 본 사이트에만 넣고, 미리보기(BASE_PATH)에는 넣지 않습니다
GA_ID = "G-ZNCEWNR0QF"
DAUM_PIN = "#DaumWebMasterTool:49886e91a149574d39e2614c0c431d23178aa43c5ca8731f009b67d83b33efbd:/Dn1va1+69DmjyIIIsTgww=="
ANALYTICS = partial("analytics.html").replace("{GA_ID}", GA_ID)
CSS_VER = hashlib.sha1((STATIC / "style.css").read_bytes()).hexdigest()[:8]         # 머리 로고 눈 깜빡임
EMAIL_JS = partial("email_js.html")              # 이메일 주소 조립
READ_MORE_JS = """<script>
(function () {
  /* 짧은 소개 끝 (+): 그 자리가 긴 소개로 바뀜. 긴 소개 끝 (−): 다시 짧은 소개로 */
  var long_ = document.getElementById('intro-long');
  if (!long_) return;
  var short = document.querySelector('.intro-short');
  var more = short.querySelector('.read-more');
  var less = long_.querySelector('.read-less');
  more.addEventListener('click', function () {
    long_.hidden = false; short.hidden = true; more.setAttribute('aria-expanded', 'true');
    less.focus({ preventScroll: true });
  });
  less.addEventListener('click', function () {
    long_.hidden = true; short.hidden = false; more.setAttribute('aria-expanded', 'false');
    more.focus({ preventScroll: true });
    var top = document.getElementById('intro').getBoundingClientRect().top;
    if (top < 0) document.getElementById('intro').scrollIntoView({ block: 'start' });
  });
})();
</script>"""
BOOK_NAV_JS = partial("book_nav_js.html")
BOOK_SIDE_JS = """<script>
(function () {
  /* 책 상세 왼쪽(표지·정보)은 그대로, 오른쪽 글만 스크롤. 왼쪽이 화면보다 길면 아래쪽이 보이도록 붙는 높이를 맞춥니다 */
  var side = document.querySelector('.book__side');
  if (!side) return;
  function fit() { side.style.top = Math.min(32, window.innerHeight - side.offsetHeight - 32) + 'px'; }
  fit(); window.addEventListener('resize', fit); window.addEventListener('load', fit);
})();
</script>"""        # 책 상세 왼쪽 목차: 지금 읽는 구역 표시
WORK_CATEGORIES = data_json("work_categories.json")   # 만든 책 제목 → 분야
WORK_COVERS = data_json("work_covers.json")           # 만든 책 제목 → 표지 파일


def email_link(addr):
    """이메일 수집 방지: 주소를 base64로 숨기고, 페이지가 열릴 때 JS가 조립합니다.
    JS가 꺼져 있으면 'name [at] domain' 글자만 보입니다."""
    addr = (addr or "").strip()
    enc = base64.b64encode(addr.encode()).decode()
    return f'<a data-e="{enc}">{e(addr.replace("@", " [at] "))}</a>'


def resolve_cover(item, name):
    """표지 칸 → 이미지 파일을 정합니다. 주소(구글 드라이브 포함)면 내려받고, 파일 이름이면 covers 폴더에서 씁니다. 비어 있으면 글자 표지가 나옵니다."""
    value = (item.get("cover") or "").strip()
    if not value:
        # 표지 칸이 비어 있어도 static/covers/<주소>.jpg(.png/.webp)가 있으면 그 파일을 씁니다
        for ext in (".jpg", ".png", ".webp"):
            if item.get("slug") and (STATIC / "covers" / f"{item['slug']}{ext}").exists():
                return f"/covers/{item['slug']}{ext}"
        return ""
    if not value.startswith("http"):
        return f"/covers/{value.lstrip('/').removeprefix('covers/')}"
    try:
        return download_image(drive_download_url(value), name)
    except Exception as err:  # noqa: BLE001
        print(f"  ! 표지를 가져오지 못했습니다 ({name}): {err}", file=sys.stderr)
        return ""


def fmt_date(value):
    """'2026-11' -> '2026년 11월', '2027' -> '2027년'"""
    v = str(value or "").strip()
    m = re.fullmatch(r"(\d{4})-(\d{1,2})", v)
    if m:
        return f"{m.group(1)}년 {int(m.group(2))}월"
    if re.fullmatch(r"\d{4}", v):
        return f"{v}년"
    return v


def status_label(book):
    date = fmt_date(book.get("pub_date"))
    return f"{date} 출간" if book.get("status") == "published" else f"{date} 출간 예정"


# 사람 이름: 시트에는 여러 명을 쉼표(또는 ·)로 나눠 적습니다.
# 사이트에서는 가운뎃점(·)으로 잇고, 좁은 자리(표지·목록·홈)에서는 세 명 이상이면 '첫 사람 외'로 줄입니다.
SHORTEN_FROM = 3


def names(value):
    return [n.strip() for n in re.split(r"\s*[,，·、/]\s*", str(value or "")) if n.strip()]


def names_ko(value, short=False):
    ns = names(value)
    if short and len(ns) >= SHORTEN_FROM:
        return f"{ns[0]} 외"
    return "·".join(ns)


def names_en(value, short=False):
    """영문 이름: A / A and B / A, B, and C. 줄이면 A et al."""
    ns = names(value)
    if short and len(ns) >= SHORTEN_FROM:
        return f"{ns[0]} et al."
    if len(ns) <= 2:
        return " and ".join(ns)
    return ", ".join(ns[:-1]) + ", and " + ns[-1]


def credit_parts(book, short=False):
    parts = []
    if book.get("author"):
        parts.append(f"{names_ko(book['author'], short)} 지음")
    if book.get("translator"):
        parts.append(f"{names_ko(book['translator'], short)} 옮김")
    return parts


def credit(book, short=False):
    return ", ".join(credit_parts(book, short))


def credit_html(book):
    """목록용(줄인 이름): 데스크톱은 '지음, 옮김' 한 줄, 모바일은 지은이/옮긴이를 줄로 나눕니다."""
    return '<span class="credit-sep">, </span>'.join(f"<span>{e(x)}</span>" for x in credit_parts(book, short=True))


def praise_html(text):
    """추천사 칸: 추천사 사이는 빈 줄로 나누고, 각 추천사의 마지막 줄을 '—'나 '-'로 시작하면 출처로 씁니다.
    예)
    읽는 내내 마음이 저렸다.
    — 김OO, 소설가
    """
    items = []
    for block in [b.strip() for b in str(text or "").split("\n\n") if b.strip()]:
        lines = [l.strip() for l in block.split("\n") if l.strip()]
        source = ""
        if len(lines) > 1 and re.match(r"^[—–-]", lines[-1]):
            source = re.sub(r"^[—–-]+\s*", "", lines.pop())
        else:
            # 같은 줄 끝에 ' — 출처'로 적은 경우
            m = re.match(r"^(.*\S)\s+[—–]\s*(\S.{0,80})$", lines[-1])
            if m:
                lines[-1], source = m.group(1), m.group(2)
        # 시트에 따옴표를 이미 적었으면 지웁니다(사이트가 따옴표를 붙여 줍니다)
        if lines:
            lines[0] = re.sub(r'^["“”\'‘’]+\s*', "", lines[0])
            lines[-1] = re.sub(r'\s*["“”\'‘’]+$', "", lines[-1])
        quote = "<br>".join(rich(l) for l in lines)
        cite = f"<figcaption>{e(source)}</figcaption>" if source else ""
        items.append(f"<figure><blockquote><p>{quote}</p></blockquote>{cite}</figure>")
    return "\n".join(items)


def attach_end(html, btn):
    """문단 끝에 버튼을 붙이되, 마지막 낱말과 한 덩어리로 묶어 버튼만 다음 줄로 떨어지지 않게 합니다."""
    k = html.rfind("</p>")
    if k == -1:
        return html + btn
    body = html[:k]
    head, sep, last = body.rpartition(" ")
    if sep and last and "<" not in last and ">" not in last:
        body = f'{head} <span class="nowrap">{last}{btn}</span>'
    else:
        body = body + btn
    return body + html[k:]


def intro_html(book):
    """짧은 소개와 긴 소개를 함께 씁니다.
    둘 다 있으면 짧은 소개 끝에 (+)를 붙이고, 누르면 그 자리가 긴 소개로 바뀝니다. 긴 소개 끝 (−)로 다시 접어요.
    하나만 있으면 그것을 그대로 보여 줍니다."""
    short, long_ = book.get("short"), book.get("description")
    if short and long_:
        more = ' <button type="button" class="read-more" aria-expanded="false" aria-controls="intro-long" aria-label="책 소개 더 읽기"><svg viewBox="0 0 20 20" aria-hidden="true"><circle cx="10" cy="10" r="10"/><path d="M10 5.5v9M5.5 10h9"/></svg></button>'
        less = ' <button type="button" class="read-more read-less" aria-controls="intro-long" aria-label="책 소개 접기"><svg viewBox="0 0 20 20" aria-hidden="true"><circle cx="10" cy="10" r="10"/><path d="M5.5 10h9"/></svg></button>'
        return (
            f'<div class="intro-short">{attach_end(paragraphs(short), more)}</div>\n'
            f'<div class="intro-long" id="intro-long" hidden>{attach_end(paragraphs(long_), less)}</div>\n'
            + READ_MORE_JS
        )
    return paragraphs(short or long_)


def toc_html(text):
    """차례: 한 줄에 한 항목. 빈 줄로 부를 나누면 사이가 조금 벌어집니다. 길어서 접어 둡니다."""
    text = (text or "").strip()
    if not text:
        return ""
    parts = [p for p in re.split(r"\n\s*\n", text) if p.strip()]
    lists = "".join(
        "<ul>" + "".join(f"<li>{rich(line.strip())}</li>" for line in part.splitlines() if line.strip()) + "</ul>"
        for part in parts
    )
    return f'<div class="toc"><div class="toc__body">{lists}</div></div>'   # 접지 않고 펼쳐 둠


def awards_html(text):
    """수상 내역: 한 줄에 하나씩. 예) 2025 퓰리처상 회고록·자서전 부문 최종 후보"""
    lines = [l.strip().lstrip("-·•").strip() for l in str(text or "").splitlines() if l.strip()]
    if not lines:
        return ""
    return '<ul class="awards">' + "".join(f"<li>{rich(l)}</li>" for l in lines) + "</ul>"


def book_section(title, inner, cls="", sid=""):
    if not inner.strip():
        return ""
    id_attr = f' id="{sid}"' if sid else ""
    return f'<section class="book-section {cls}"{id_attr}><h2 class="caps-ko">{title}</h2>{inner}</section>'


def rich(text):
    """글자를 안전하게 바꾸고, **굵게**·__기울임__ 표시한 부분만 살립니다. 줄바꿈은 그대로 살립니다."""
    html = e(text)
    html = re.sub(r"\*\*(.+?)\*\*", r"<strong>\1</strong>", html, flags=re.S)
    html = re.sub(r"__(.+?)__", r"<em>\1</em>", html, flags=re.S)
    return html.replace("\n", "<br>")


def plain(text):
    """굵게 표시(**)를 뺀 글자. 검색 설명 등에 씁니다."""
    return re.sub(r"__(.+?)__", r"\1", re.sub(r"\*\*(.+?)\*\*", r"\1", str(text or ""), flags=re.S), flags=re.S)


def line_paragraphs(text):
    """빈 줄은 문단, 칸 안의 줄바꿈은 한 줄씩(span.ln). 줄마다 길이를 고르게 감싸려고 따로 나눕니다(영문 소개)."""
    blocks = [p.strip() for p in str(text or "").split("\n\n") if p.strip()]
    return "\n".join(
        "<p>" + "".join(f'<span class="ln">{rich(l.strip())}</span>' for l in b.split("\n") if l.strip()) + "</p>"
        for b in blocks
    )


def paragraphs(text):
    blocks = [p.strip() for p in str(text or "").split("\n\n") if p.strip()]
    return "\n".join(f"<p>{rich(p)}</p>" for p in blocks)


def cover(book, size="m", link=True, dark=False):
    """실제 표지가 있으면 이미지를, 없으면 흰 바탕의 글자 표지를 그립니다.
    글자 표지 안에는 제목·지은이·옮긴이와, 오른쪽 위에 출간 연도가 들어갑니다."""
    year = str(book.get("pub_date") or "")[:4]
    if book.get("cover"):
        body = f'<img src="{e(book["cover"])}" alt="『{e(book["title"])}』 표지" loading="lazy">'
        cls = f"cover cover--{size} cover--image"
    else:
        credit_lines = "".join(f"<span>{e(x)}</span>" for x in credit_parts(book, short=True))
        year_html = f'<span class="cover__year">{e(year)}</span>' if year else ""
        body = (
            f'{year_html}'
            f'<span class="cover__title">{book["title_html"]}</span>'
            f'<span class="cover__credit">{credit_lines}</span>'
        )
        cls = f"cover cover--{size}" + (" cover--dark" if dark else " cover--next" if book.get("is_next") else "")
    label = f"『{book['title']}』 {credit(book)}, {status_label(book)}"
    if link:
        return f'<a class="{cls}" href="/books/{e(book["slug"])}/" aria-label="{e(label)}">{body}</a>'
    return f'<div class="{cls}" role="img" aria-label="{e(label)}">{body}</div>'


# SNS: 시트 칸 이름(코드 이름) → 링크 모양. 이름은 페이지마다 다르게 씁니다.
SOCIALS = (
    ("instagram", "https://www.instagram.com/{}/"),
    ("twitter", "https://x.com/{}"),
    ("bluesky", "https://bsky.app/profile/{}"),
)
SOCIAL_LABELS = {
    "ko": {"instagram": "인스타그램", "twitter": "트위터", "bluesky": "블루스카이"},
    "en": {"instagram": "Instagram", "twitter": "Twitter", "bluesky": "Bluesky"},
}


def social_url(value, pattern):
    """'@migan.press' 같은 계정 이름도, 전체 링크도 받아 줍니다."""
    value = (value or "").strip()
    if not value or value.startswith("http"):
        return value
    return pattern.format(value.lstrip("@"))


def social_handle(value):
    value = (value or "").strip()
    if value.startswith("http"):
        return value.rstrip("/").rsplit("/", 1)[-1]
    return value if value.startswith("@") else f"@{value}"


def social_rows(site, lang="ko"):
    """연락처 표에 넣을 SNS 줄: (이름, 링크)."""
    return [
        (SOCIAL_LABELS[lang][key], f'<a href="{e(social_url(site[key], pattern))}">{e(social_handle(site[key]))}</a>')
        for key, pattern in SOCIALS
        if site.get(key)
    ]


def contact_table(rows):
    return '<dl class="meta about-contact">' + "".join(f"<div><dt>{k}</dt><dd>{v}</dd></div>" for k, v in rows) + "</dl>"


def social_icons(site, lang="ko"):
    """꼬리의 SNS 아이콘 링크. static/icons/{instagram,twitter,bluesky}.svg 파일이 있으면 그 아이콘을,
    없으면 이름 글자를 보여 줍니다. 공식 아이콘은 각 회사 브랜드 자료에서 받아 넣으세요."""
    out = []
    for key, pattern in SOCIALS:
        if not site.get(key):
            continue
        name = SOCIAL_LABELS["en"][key]
        path = STATIC / "icons" / f"{key}.svg"
        if path.exists():
            svg = path.read_text(encoding="utf-8")
            svg = re.sub(r"<\?xml.*?\?>|<!--.*?-->", "", svg, flags=re.S).strip()
            svg = re.sub(r'\s(fill|stroke)="(?!none)(#[0-9a-fA-F]{3,8}|black|white|rgb\([^)]*\))"', r' \1="currentColor"', svg)
            svg = re.sub(r"<svg\b[^>]*>", lambda m: re.sub(r'\s(width|height)="[^"]*"', "", m.group(0)).replace("<svg", '<svg class="icon" aria-hidden="true"', 1), svg, count=1)
            inner = svg
        else:
            inner = f'<span class="social__text">{name}</span>'
        label = f"Migan Press on {name}" if lang == "en" else f"미간 {SOCIAL_LABELS['ko'][key]}"
        out.append(f'<a href="{e(social_url(site[key], pattern))}" aria-label="{e(label)}">{inner}</a>')
    return "".join(out)


def curly_quotes(t):
    """곧은 따옴표(' ")를 굽은 따옴표로 바꿉니다. 글자 사이의 '는 ’(don’t), 여는 자리는 ‘ “, 닫는 자리는 ’ ”."""
    t = t.replace("&#x27;", "'").replace("&quot;", '"')
    t = re.sub(r"(?<=\w)'(?=\w)", "’", t)
    t = re.sub(r"(^|[\s(\[>—-])'", "\\1‘", t)
    t = t.replace("'", "’")
    t = re.sub(r'(^|[\s(\[>—-])"', "\\1“", t)
    return t.replace('"', "”")


def kern_brackets(html_text):
    """본문의 곧은 따옴표를 둥근 따옴표로 바꿉니다(낫표 「」『』 간격은 글꼴 그대로 둡니다).
    태그 안(속성)과 script·style 안은 건드리지 않습니다."""
    parts = re.split(r"(<script.*?</script>|<style.*?</style>|<[^>]+>)", html_text, flags=re.S)
    for i in range(0, len(parts), 2):
        parts[i] = curly_quotes(parts[i])
    return "".join(parts)


def footer_biz(site, lang):
    """푸터 사업자 정보: 시트 '사이트 정보' 탭의 '푸터 사업자 정보'/'영문 푸터 사업자 정보'. 비어 있으면 아무것도 안 보입니다."""
    text = (site.get("footer_en") if lang == "en" else site.get("footer_ko")) or ""
    lines = [e(line.strip()) for line in text.strip().split("\n") if line.strip()]
    return f'<p class="biz-info">{"<br>".join(lines)}</p>' if lines else ""


# 구조화 데이터(JSON-LD): 화면에는 보이지 않고, 검색엔진·AI가 책·출판사 정보를 정확히 읽도록 <head>에 넣습니다.
PUBLISHER_LD = {"@type": "Organization", "name": "미간", "alternateName": "Migan Press", "url": SITE_URL + "/"}


def json_ld(data):
    if not data:
        return ""
    text = json.dumps(data, ensure_ascii=False, separators=(",", ":")).replace("</", "<\\/")
    return f'<script type="application/ld+json">{text}</script>\n'


def ld_people(value):
    return [{"@type": "Person", "name": n} for n in names(value)]


def ld_date(value):
    v = str(value or "").strip()
    m = re.match(r"(\d{4})[-./](\d{1,2})(?:[-./](\d{1,2}))?", v)
    if m:
        return f"{m.group(1)}-{int(m.group(2)):02d}" + (f"-{int(m.group(3)):02d}" if m.group(3) else "")
    return v if re.fullmatch(r"\d{4}", v) else ""


def abs_url(u):
    u = str(u or "").strip()
    return u if re.match(r"https?://", u, re.I) else (SITE_URL + u if u.startswith("/") else "")


def organization_ld(site):
    org = {"@context": "https://schema.org", **PUBLISHER_LD,
           "logo": SITE_URL + "/og/migan-og-ko.png"}
    same = [social_url(site[k], pat) for k, pat in SOCIALS if site.get(k)]
    if same:
        org["sameAs"] = same
    if site.get("email"):
        org["email"] = str(site["email"]).strip()
    return org


def book_ld(book):
    url = f"{SITE_URL}/books/{book['slug']}/"
    d = {"@context": "https://schema.org", "@type": "Book", "@id": url + "#book", "url": url,
         "name": book["title"].replace("/", " ").replace("  ", " ").strip(), "inLanguage": "ko", "publisher": PUBLISHER_LD}
    if book.get("subtitle"):
        d["alternativeHeadline"] = book["subtitle"]
    if book.get("author"):
        d["author"] = ld_people(book["author"])
    if book.get("translator"):
        d["translator"] = ld_people(book["translator"])
    if book.get("isbn"):
        d["isbn"] = re.sub(r"[^0-9Xx]", "", str(book["isbn"]))
    if ld_date(book.get("pub_date")):
        d["datePublished"] = ld_date(book.get("pub_date"))
    if re.fullmatch(r"\d+", str(book.get("pages") or "").strip()):
        d["numberOfPages"] = int(str(book["pages"]).strip())
    if abs_url(book.get("cover")):
        d["image"] = abs_url(book.get("cover"))
    desc = plain(book.get("short") or book.get("tagline") or "")
    if desc:
        d["description"] = re.sub(r"\s+", " ", desc.replace("/", " ")).strip()
    if book.get("original_title"):
        work = {"@type": "Book", "name": book["original_title"]}
        if book.get("original_author"):
            work["author"] = [{"@type": "Person", "name": n} for n in names(book["original_author"])]
        d["translationOfWork"] = work
    stores = [str(book.get(k)).strip() for k in ("kyobo", "yes24", "aladin") if re.match(r"https?://", str(book.get(k) or "").strip(), re.I)]
    if stores:
        d["sameAs"] = stores
    price = re.sub(r"[^0-9]", "", str(book.get("price") or ""))
    if price and book.get("status") == "published":
        d["offers"] = {"@type": "Offer", "price": int(price), "priceCurrency": "KRW",
                       **({"url": stores[0]} if stores else {})}
    return d


def layout(site, *, title, body, current="", description="", image="", path="/", lang="ko", ld=None):
    body = kern_brackets(body)
    full_title = f"{title} | 미간" if title else "출판사 미간 | Migan Press"   # 검색 결과·링크 미리보기에 뜨는 제목
    if lang == "en":
        full_title = "Migan Press"
    desc = description or site.get("tagline", "").replace("/", " ")
    # 링크 썸네일: 책 표지가 있으면 표지, 없으면 빨강 바탕 로고 이미지(1200×630)
    if image:
        og_image = f'<meta property="og:image" content="{SITE_URL}{e(image)}">\n<meta name="twitter:card" content="summary_large_image">\n'
    else:
        og = "/og/migan-og-en.png" if lang == "en" else "/og/migan-og-ko.png"
        og_image = (f'<meta property="og:image" content="{SITE_URL}{og}">\n'
                    '<meta property="og:image:width" content="1200">\n<meta property="og:image:height" content="630">\n'
                    f'<meta property="og:image:alt" content="{"MIGAN logo" if lang == "en" else "미간 로고"}">\n'
                    '<meta name="twitter:card" content="summary_large_image">\n')
    socials = social_icons(site, lang)
    head_extra = '<meta name="robots" content="noindex">' if path == "/404.html" else f'<link rel="canonical" href="{SITE_URL}{e(path)}">'
    alternates = (
        f'<link rel="alternate" hreflang="ko" href="{SITE_URL}/">\n'
        f'<link rel="alternate" hreflang="en" href="{SITE_URL}/en/">'
        if path in ("/", "/en/") else ""
    )

    def nav_link(href, label, key):
        attr = ' aria-current="page"' if current == key else ""
        return f'<a href="{href}"{attr}>{label}</a>'

    if lang == "en":
        nav_html = '<nav class="site-nav" aria-label="Language"><a class="lang-ko" href="/" lang="ko" aria-label="한국어"><span class="lang-ko__ko">한국어</span><span class="lang-ko__en" aria-hidden="true">KOR</span></a></nav>'
    else:
        nav_html = f"""<nav class="site-nav" aria-label="주 메뉴">
{nav_link('/books/', '책', 'books')}
{nav_link('/about/', '소개', 'about')}
{nav_link('/newsletter/', e(nl_text(site, 'nl_menu')), 'newsletter')}
<a class="lang" href="/en/" aria-label="English"><svg viewBox="0 0 24 24" width="20" height="20" fill="none" stroke="currentColor" stroke-width="1.5" stroke-linecap="round" aria-hidden="true"><circle cx="12" cy="12" r="9.25"/><ellipse cx="12" cy="12" rx="4" ry="9.25"/><path d="M2.75 12h18.5M4.2 7.2h15.6M4.2 16.8h15.6"/></svg><span class="lang__en" aria-hidden="true">ENG</span></a>
</nav>"""

    return f"""<!doctype html>
<html lang="{lang}">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
{"" if BASE_PATH else ANALYTICS}
<title>{e(full_title)}</title>
<meta name="description" content="{e(desc)}">
<meta property="og:title" content="{e(full_title)}">
<meta property="og:description" content="{e(desc)}">
<meta property="og:url" content="{SITE_URL}{e(path)}">
<meta property="og:type" content="website">
<meta property="og:locale" content="{'en_US' if lang == 'en' else 'ko_KR'}">
{og_image}{head_extra}
{alternates}
{json_ld(ld)}<link rel="preconnect" href="https://cdn.jsdelivr.net" crossorigin>
<link rel="preconnect" href="https://use.typekit.net" crossorigin>
<link rel="stylesheet" href="https://cdn.jsdelivr.net/gh/orioncactus/pretendard@v1.3.9/dist/web/variable/pretendardvariable-dynamic-subset.min.css">
<link rel="stylesheet" href="https://use.typekit.net/vhg0lao.css">
<link rel="stylesheet" href="/style.css?v={CSS_VER}">
<meta name="naver-site-verification" content="d1a5a1baae8ef7aef320843f689eef5201eb0998">
<meta name="msvalidate.01" content="2D440E6D07A34D0B86CA833813A47251">
<link rel="icon" href="/favicon.svg?v=2" type="image/svg+xml">
<link rel="icon" href="/favicon-48.png?v=2" sizes="48x48" type="image/png">
<link rel="apple-touch-icon" href="/apple-touch-icon.png?v=2">
</head>
<body{' class="is-en"' if lang == 'en' else ''}>
<header class="site-header">
<a class="logo" href="/" aria-label="{'Migan Press — Korean homepage' if lang == 'en' else '미간 처음으로'}">{LOGO_HEADER}</a>
{nav_html}
</header>
<main>
{body}
</main>
{FOOTER_BAND}
<footer class="site-footer">
<nav class="social" aria-label="{'Social media' if lang == 'en' else '미간 SNS'}">{socials}</nav>
<div class="site-footer__right">
{footer_biz(site, lang)}
<p class="copyright">© Migan Press. All rights reserved.</p>
</div>
</footer>
{BLINK_JS}
{EMAIL_JS}
</body>
</html>
"""


def book_row(book):
    return f"""<a class="book-row split" href="/books/{e(book['slug'])}/">
<span class="book-row__title">{e(book['title'])}</span>
<span class="book-row__meta"><span class="credit-line">{credit_html(book)}</span>{f'<span class="muted">{e(status_label(book))}</span>' if book.get("status") != "published" else ""}</span>
</a>"""


def book_list(books):
    return '<div class="book-list">' + "\n".join(book_row(b) for b in books) + "</div>"


def cover_card(b, size="m"):
    """표지만 보여 줍니다. 제목·지은이·옮긴이·연도는 표지 안에 있어요."""
    return f'<article class="card">{cover(b, size)}</article>'


def next_book(books):
    """바로 다음에 나올 책: 출간 예정 가운데 가장 이른 책(없으면 가장 최근에 나온 책)."""
    upcoming = sorted((b for b in books if b.get("status") != "published"), key=lambda b: str(b.get("pub_date", "")))
    published = sorted((b for b in books if b.get("status") == "published"), key=lambda b: str(b.get("pub_date", "")), reverse=True)
    return upcoming[0] if upcoming else (published[0] if published else None)


def featured_book(books):
    """첫 화면 맨 위 책: 가장 최근에 나온 책(출간된 책이 없으면 가장 먼저 나올 예정 책)."""
    published = sorted((b for b in books if b.get("status") == "published"), key=lambda b: str(b.get("pub_date", "")), reverse=True)
    return published[0] if published else next_book(books)


def page_home(site, books):
    feature = featured_book(books)

    feature_html = ""
    if feature:
        upcoming_book = feature.get("status") != "published"
        label = "출간 예정 도서" if upcoming_book else "새로 나온 책"
        when = fmt_date(feature.get("pub_date")) + (" 출간 예정" if upcoming_book else " 출간")
        feature_html = f"""<section class="feature split" aria-labelledby="feature-title">
<div class="feature__cover">{cover(feature, 'l', dark=True)}</div>
<div class="feature__text">
{f'<p class="feature__when muted">{e(when)}</p>' if upcoming_book else ''}
<h2 id="feature-title"><a href="/books/{e(feature['slug'])}/">{e(feature['title'])}</a>{f'<span class="sub">{e(feature["subtitle"])}</span>' if feature.get("subtitle") else ""}</h2>
<p>{e(credit(feature, short=True))}</p>
<div class="feature__tagline prose">{line_paragraphs(feature.get('tagline') or feature.get('short'))}</div>
<a class="more" href="/books/{e(feature['slug'])}/">자세히 보기</a>
</div>
</section>"""

    cards = "\n".join(cover_card(b, "s") for b in books)
    body = f"""<h1 class="visually-hidden">미간 MIGAN</h1>
{feature_html}
<section class="shelf" aria-labelledby="shelf-title">
<div class="shelf-head"><h2 id="shelf-title">미간의 책</h2><a class="more" href="/books/">모두 보기</a></div>
<div class="book-grid book-grid--5">
{cards}
</div>
</section>"""
    home_desc = " ".join(x for x in (site.get("about_heading", ""), plain(site.get("about_text", ""))) if x).strip()
    return layout(site, title="", body=body, path="/", description=home_desc, ld=organization_ld(site))


def page_books(site, books):
    cards = "\n".join(cover_card(b) for b in books)
    body = f"""<section class="page-head split">
<h1 class="visually-hidden">책</h1>
<div class="view-toggle" role="group" aria-label="보기 방식">
<button type="button" data-view="list" aria-pressed="true" aria-label="목록으로 보기" title="목록으로 보기"><svg viewBox="0 0 20 20" aria-hidden="true"><path d="M2 4.5h16M2 10h16M2 15.5h16"/></svg></button>
<button type="button" data-view="grid" aria-pressed="false" aria-label="표지로 보기" title="표지로 보기"><svg viewBox="0 0 20 20" aria-hidden="true"><rect x="2" y="2" width="6.5" height="6.5"/><rect x="11.5" y="2" width="6.5" height="6.5"/><rect x="2" y="11.5" width="6.5" height="6.5"/><rect x="11.5" y="11.5" width="6.5" height="6.5"/></svg></button>
</div>
</section>
<section class="books" data-current="list">
<div class="book-grid">
{cards}
</div>
{book_list(books)}
</section>
<script>
(function () {{
  var root = document.querySelector('.books');
  var buttons = document.querySelectorAll('.view-toggle button');
  function set(view) {{
    root.setAttribute('data-current', view);
    buttons.forEach(function (b) {{ b.setAttribute('aria-pressed', String(b.dataset.view === view)); }});
  }}
  buttons.forEach(function (b) {{ b.addEventListener('click', function () {{ set(b.dataset.view); }}); }});
}})();
</script>"""
    return layout(site, title="책", body=body, current="books", path="/books/")


def download_href(url):
    """구글 드라이브 공유 링크는 바로 내려받는 주소로 바꿉니다. 그 밖의 주소는 그대로 씁니다."""
    url = (url or "").strip()
    if not url:
        return ""
    if not url.startswith("http"):
        return f"/files/{url.lstrip('/').removeprefix('files/')}"
    return drive_download_url(url)


def dl_name(book, label, href):
    """내려받을 때 저장되는 이름: 미간_책 제목_보도자료.pdf (확장자는 파일 그대로)"""
    ext = os.path.splitext(href.split("?")[0])[1] or ""
    kind = "보도자료" if label == "보도자료" else "표지"
    return f"미간_{book['title']}_{kind}{ext}"


def downloads_html(book):
    """관련 자료 받기: 보도자료와 표지 파일. 시트에 링크가 있는 것만 보여 줍니다."""
    items = []
    press = book.get("press_kit")
    if not press and book.get("slug") and (STATIC / "files" / f"{book['slug']}-press.pdf").exists():
        press = f"{book['slug']}-press.pdf"   # 보도자료 칸이 비어 있어도 static/files/<주소>-press.pdf가 있으면 씁니다
    if press:
        items.append(("보도자료", download_href(press)))
    cover_file = book.get("cover_file")
    if not cover_file and book.get("slug"):
        # 표지 파일 칸이 비어 있어도 static/files/<주소>-cover.jpg(.png)가 있으면 고해상도 표지로 씁니다
        for ext in (".jpg", ".png"):
            if (STATIC / "files" / f"{book['slug']}-cover{ext}").exists():
                cover_file = f"{book['slug']}-cover{ext}"
                break
    if cover_file:
        items.append(("표지 이미지", download_href(cover_file)))
    if not items:
        return ""
    links = "".join(
        f'<li><a href="{e(href)}" download="{e(dl_name(book, label, href))}" target="_blank" rel="noopener" data-ga="download" data-item="{label}" data-book="{e(book["title"])}">{label}<span aria-hidden="true"> ↓</span></a></li>'
        for label, href in items
    )
    return f'<div class="downloads" id="downloads"><ul>{links}</ul></div>'


def fmt_size(v):
    """'120*188' → '120×188mm'"""
    v = (v or "").strip()
    return re.sub(r"(\d+)\s*[*xX×]\s*(\d+)(\s*mm)?", lambda m: f"{m.group(1)}×{m.group(2)}mm", v)


def fmt_pages(v):
    """'320' 또는 '320면' → '320면'"""
    v = (v or "").strip()
    return f"{v}면" if re.fullmatch(r"\d+", v) else v


def fmt_price(v):
    """'18000' 또는 '18000원' → '18,000원'"""
    v = (v or "").strip()
    m = re.fullmatch(r"([\d,]+)\s*원?", v)
    return f"{int(m.group(1).replace(',', '')):,}원" if m else v


def page_book(site, books, i):
    book = books[i]
    nxt = books[i + 1] if i + 1 < len(books) else None
    rows = []
    ko_title = book["title"] + (f": {book['subtitle']}" if book.get("subtitle") else "")
    rows.append(("제목", e(ko_title)))   # 한국어판 제목: 부제
    if book.get("original_title"):
        orig = f"<cite>{e(book['original_title'])}</cite>"   # 영문 책 제목은 이탤릭, 부제는 싣지 않음
        if book.get("original_author"):
            orig += f" by {e(names_en(book['original_author']))}"
        rows.append(("원서", orig))
    pub = fmt_date(book.get("pub_date"))
    if pub:
        rows.append(("발행일", e(pub if book.get("status") == "published" else f"{pub} 예정")))
    if book.get("size"):
        rows.append(("판형", e(fmt_size(book["size"]))))
    if book.get("binding"):
        rows.append(("사양", e(book["binding"])))
    if book.get("pages"):
        rows.append(("면수", e(fmt_pages(book["pages"]))))
    if book.get("price"):
        rows.append(("정가", e(fmt_price(book["price"]))))
    if book.get("isbn"):
        isbn = book["isbn"] + (f" {book['add_code']}" if book.get("add_code") else "")
        rows.append(("ISBN", e(isbn)))
    # 시트에 적힌 서점 주소는 http(s)로 시작할 때만 링크로 씀(다른 형식의 주소가 섞여 들어가 스크립트처럼 실행되는 일 방지)
    stores = [(n, str(book.get(k)).strip()) for n, k in (("교보문고", "kyobo"), ("예스24", "yes24"), ("알라딘", "aladin")) if re.match(r"https?://", str(book.get(k) or "").strip(), re.I)]
    if stores:
        rows.append(("구입처", '<span class="stores">' + "".join(f'<a href="{e(u)}" target="_blank" rel="noopener" data-ga="store" data-store="{n}" data-book="{e(book["title"])}">{n}<span aria-hidden="true">↗</span></a>' for n, u in stores) + "</span>"))
    dl = "\n".join(f"<div><dt>{k}</dt><dd>{v}</dd></div>" for k, v in rows)
    # 휴대폰에서만 표지 오른쪽에 보이는 구매 링크
    buy_m = ('<ul class="buy-m" aria-label="구입처">' + "".join(f'<li><a href="{e(u)}" target="_blank" rel="noopener" data-ga="store" data-store="{n}" data-book="{e(book["title"])}">{n}<span aria-hidden="true">↗</span></a></li>' for n, u in stores) + "</ul>") if stores else ""
    note = '<p class="meta-note">출간 이후 상세 정보는 바뀔 수 있습니다.</p>' if book.get("status") != "published" else ""
    downloads = downloads_html(book)
    subtitle = f'<span class="sub">{e(book["subtitle"])}</span>' if book.get("subtitle") else ""
    nxt_title = e(nxt["title"]) if nxt else ""
    next_html = (
        f'<a class="next" href="/books/{e(nxt["slug"])}/"><span class="pager__label">다음 책</span><span>{nxt_title}</span></a>'
        if nxt
        else '<a class="next" href="/books/"><span class="pager__label">처음으로</span><span>책 목록</span></a>'
    )
    # 본문 구역: (구역 id, 머리말, 내용). 내용이 있는 구역만 싣고, 왼쪽 목차에도 그 구역만 넣습니다.
    bio = lambda key: f'<div class="prose">{paragraphs(book.get(key))}</div>' if book.get(key) else ""
    sections = [
        ("praise", "추천의 말", praise_html(book.get("praise")), "praise"),
        ("toc", "차례", toc_html(book.get("toc")), "toc-section"),   # 차례는 추천의 말 다음
        ("awards", "수상 내역", awards_html(book.get("awards")), "awards-section"),
        ("author", "지은이", bio("author_bio"), ""),
        ("translator", "옮긴이", bio("translator_bio"), ""),
    ]
    sections = [x for x in sections if x[2].strip()]
    sections_html = "\n".join(book_section(t, inner, cls, sid) for sid, t, inner, cls in sections)
    nav_items = [("intro", "책 소개")] + [(sid, t) for sid, t, _, _ in sections]
    section_nav = (
        '<nav class="book-nav" aria-label="이 책의 구역"><ul>'
        + "".join(f'<li><a href="#{sid}">{t}</a></li>' for sid, t in nav_items)
        + "</ul></nav>"
    ) if len(nav_items) > 1 else ""
    body = f"""<article class="book">
<div class="book__side">
<div class="book__cover">{cover(book, 'xl', link=False, dark=True)}{buy_m}</div>
<div class="book__meta">
<dl class="meta">
{dl}
</dl>
{downloads}
{note}
{section_nav}
</div>
</div>
<div class="book__text">
<header>
{f'<p class="muted">{e(status_label(book))}</p>' if book.get("status") != "published" else ""}
<h1>{e(book['title'])}{subtitle}</h1>
<p>{e(credit(book))}</p>
</header>
<div class="prose" id="intro">
<p class="lead">{rich(book.get('tagline'))}</p>
{intro_html(book)}
</div>
{sections_html}
</div>
</article>
{BOOK_NAV_JS if section_nav else ""}
{BOOK_SIDE_JS}
<nav class="pager" aria-label="다른 책">
<a class="back" href="/books/">← 목록으로</a>
{next_html}
</nav>"""
    page_title = book["title"] + (f" | {names_ko(book['author'])} 지음" if book.get("author") else "")
    return layout(site, title=page_title, body=body, current="books",
                  description=plain(book.get("tagline") or book.get("short", "")), image=book.get("cover", ""),
                  path=f"/books/{book['slug']}/", ld=book_ld(book))


def work_card(w):
    meta = " · ".join(x for x in (w.get("author"), w.get("year")) if x)
    full = ", ".join(x for x in (
        f"{w['author']} 지음" if w.get("author") else "",
        f"{w['translator']} 옮김" if w.get("translator") else "",
        w.get("publisher"), w.get("year"),
    ) if x)
    if w.get("cover"):
        img = f'<img src="{e(w["cover"])}" alt="『{e(w["title"])}』 표지" loading="lazy">'
        cover_html = f'<div class="cover cover--xs cover--image">{img}</div>'
    else:
        cover_html = (
            f'<div class="cover cover--xs">'
            f'<span class="cover__title">{e(w["title"])}</span></div>'
        )
    return f"""<li class="work" title="{e(full)}">
{cover_html}
<span class="work__title">{e(w['title'])}</span>
<span class="muted">{e(meta)}</span>
</li>"""


def about_contact(site):
    """소개글 아래 연락처 표: 찾아오시는 길, 이메일, 인스타그램, 트위터."""
    rows = [("찾아오시는 길", e(site.get("visit") or "아직은 찾아오실 수 없습니다. 문의는 이메일로 부탁드립니다."))]
    if site.get("email"):
        rows.append(("이메일", email_link(site["email"])))
    return contact_table(rows + social_rows(site, "ko"))


# 시트 '사이트 정보' 탭의 링크 행 이름 → 사이트 항목. 인터뷰·기고로 나뉘고, 옛 '대표 링크'는 구분 없이 맨 위에 나옵니다
LINK_ROWS = {"대표 링크": "person_links", "인터뷰": "links_interview", "기고": "links_essay",
             "인터뷰 링크": "links_interview", "기고 링크": "links_essay"}   # 뒤 둘은 예전 이름
NEWSLETTER_LINKS = []   # 시트 '미간사이' 탭에서 읽은, 스티비로 바로 연결하는 글
NEWSLETTER_POSTS = []   # 게재된 '미간사이' 글. 하나도 없으면 메뉴와 페이지를 만들지 않습니다
PERSON_LINKS_TITLE = "인터뷰·기고 보기"   # 대표 링크 묶음을 펼치는 단추 글자

def _link_items(text):
    items = []
    for line in str(text or "").splitlines():
        line = line.strip()
        if not line:
            continue
        label, _, url = line.rpartition("|") if "|" in line else ("", "", line)
        label, url = label.strip() or url.strip(), url.strip()
        if url.startswith("http"):
            items.append(f'<li><a href="{e(url)}" target="_blank" rel="noopener">{e(label)}<span aria-hidden="true"> ↗</span></a></li>')
    return items


def person_links_html(site):
    """대표 소개 아래 바깥 링크. 시트 '인터뷰 링크'·'기고 링크' 행(이름·주소)을 두 란으로 보여 줍니다.
    옛 '대표 링크' 행은 구분 없이 맨 위에 나옵니다."""
    parts = []
    loose = _link_items(site.get("person_links"))
    if loose:
        parts.append(f'<ul class="person__links-list">{"".join(loose)}</ul>')
    for key, head in (("links_interview", "인터뷰"), ("links_essay", "기고")):
        items = _link_items(site.get(key))
        if items:
            parts.append(f'<div class="person__links-group"><p class="person__links-head">{head}</p><ul class="person__links-list">{"".join(items)}</ul></div>')
    return f'<div class="person__links" id="person-links-list" hidden>{"".join(parts)}</div>' if parts else ""


def page_about(site, works):
    works_html = ""
    if works:
        # '분야' 칸이 있으면 분야별로 묶습니다. 분야 순서는 시트에 처음 나온 순서를 따릅니다.
        groups = {}
        for w in works:
            cat = (w.get("category") or "").strip() or WORK_CATEGORIES.get(w.get("title", "").strip(), "")
            groups.setdefault(cat, []).append(w)
        # 분야가 있는 책(예: 만화)은 제목 없이 같은 목록의 뒤쪽에 이어 붙입니다
        ordered = sorted(groups.items(), key=lambda kv: kv[0] != "")
        lists = '<ul class="works">' + "".join(
            work_card(w).replace('<li class="work"', f'<li class="work" data-group="{gi}"', 1)
            for gi, (_cat, ws) in enumerate(ordered)
            for w in sorted(ws, key=lambda w: -int(re.sub(r"\D", "", w.get("year") or "") or 0))
        ) + "</ul>"
        works_html = f"""<section class="works-block" id="works" aria-label="만든 책" hidden>
{lists}
</section>
"""
    body = f"""<section class="about-motion"><img class="logo-motion" src="/motion/migan-motion-ko-red.svg" alt="미간 로고" width="879" height="583"></section>
{MOTION_JS}
<section class="about-hero split">
<h1 class="about-hero__left">{e(site.get('about_heading'))}</h1>
<div class="about-hero__right"><div class="prose"><p>{e(site.get('about_text'))}</p></div>
{about_contact(site)}</div>
</section>
<section class="person split" aria-labelledby="person-name">
<div class="person__left">
<p class="caps-ko">만드는 사람</p>
<h2 id="person-name">{e(site.get('person_name'))}</h2>
</div>
<div class="person__right"><div class="prose">{paragraphs(site.get('person_bio'))}</div>
{'<button type="button" class="works-toggle" aria-expanded="false" aria-controls="works" data-label="만든 책 보기">만든 책 보기</button>' if works else ''}</div>
</section>
{works_html}
{f'<div class="person-links split"><div></div><div class="person-links__body"><button type="button" class="works-toggle" aria-expanded="false" aria-controls="person-links-list" data-label="{PERSON_LINKS_TITLE}">{PERSON_LINKS_TITLE}</button>{links}</div></div>' if (links := person_links_html(site)) else ''}"""
    body += """
<script>
(function () {
  /* '만든 책 보기', '인터뷰·기고 보기'를 누르면 아래 목록을 펼치고 접습니다 */
  [].slice.call(document.querySelectorAll('.works-toggle')).forEach(function (btn) {
    var list = document.getElementById(btn.getAttribute('aria-controls'));
    if (!list) return;
    btn.addEventListener('click', function () {
      var open = btn.getAttribute('aria-expanded') !== 'true';
      btn.setAttribute('aria-expanded', String(open));
      btn.textContent = open ? '접기' : btn.getAttribute('data-label');
      list.hidden = !open;
    });
  });
})();
</script>"""
    return layout(site, title="소개", body=body, current="about", path="/about/")


def _nl_date(d):
    m = re.match(r"(\d{4})-(\d{2})-(\d{2})", d or "")
    return f"{m.group(1)}.{int(m.group(2))}.{int(m.group(3))}." if m else (d or "")


def page_newsletter(site, posts):
    items = "".join(
        f'<li class="nl-item"><a href="{e(p["stibee"]) if not p["slug"] else "/newsletter/" + e(p["slug"]) + "/"}"{"" if p["slug"] else " target=\"_blank\" rel=\"noopener\""}><time class="nl-date">{e(_nl_date(p["date"]))}</time>'
        f'<span class="nl-title">{e(p["title"])}</span>'
        + (f'<span class="nl-summary">{e(p["summary"])}</span>' if p["summary"] else "") + "</a></li>"
        for p in posts)
    intro = f'<p class="nl-lead">{e(site["newsletter_intro"])}</p>' if site.get("newsletter_intro") else ""
    body = f"""<section class="nl-index split">
<div class="nl-index__left">
<h1 class="nl-logo"><img src="/newsletter/migansai-horizontal-red.svg" alt="{e(nl_text(site, "nl_title"))}" width="360" height="49"></h1>
{intro}
{newsletter_subscribe(site)}
</div>
<div class="nl-index__right">
{f'<ul class="nl-list">{items}</ul>' if items else ''}
</div>
</section>"""
    return layout(site, title=nl_text(site, "nl_title"), body=body, current="newsletter", path="/newsletter/",
                  description=site.get("newsletter_intro") or "미간의 뉴스레터 '미간사이' 구독 신청")


NL_TEXT = {   # 시트 '사이트 정보' 탭의 '미간사이 …' 행이 비어 있을 때 쓰는 문안
    "nl_menu": "미간사이", "nl_title": "", "nl_sub_title": "뉴스레터 신청하기", "nl_sub_link": "구독 페이지에서 신청하기",
    "nl_email_label": "이메일 주소", "nl_agree": "(필수) 개인정보 수집 및 이용에 동의합니다.",
    "nl_privacy_title": "개인정보 수집 및 이용",
    "nl_privacy": "뉴스레터 발송에 필요한 최소한의 개인정보(이메일 주소)만 수집하며, 다른 용도로 쓰지 않습니다. 구독을 취소하시거나 서비스가 끝나면 바로 삭제합니다.",
    "nl_submit": "신청하기 →", "nl_newer": "← 더 최근 레터", "nl_older": "이전 레터 →", "nl_to_list": "목록으로", "nl_origin": "스티비에서 보기",
}


def nl_text(site, key):
    """뉴스레터 페이지 문안: 시트 값이 있으면 그것, 없으면 기본 문안. 제목은 메뉴 이름과 같아요."""
    v = (site.get(key) or "").strip()
    if not v and key == "nl_title":
        v = (site.get("nl_menu") or "").strip() or NL_TEXT["nl_menu"]
    return v or NL_TEXT[key]


def newsletter_subscribe(site, h1=False):
    """구독란. 시트 '사이트 정보'의 '미간사이 구독 폼 주소'가 있으면 이메일 입력칸, 없으면 스티비 구독 페이지 링크만."""
    page = site.get("newsletter_page") or "https://migan.stibee.com/"
    action = site.get("newsletter_form_action") or ""
    t = lambda k: e(nl_text(site, k))
    form = ""
    if action:
        form = f"""<form class="nl-sub__form" action="{e(action)}" method="post" target="_blank">
<label for="nl-email">{t('nl_email_label')}<span aria-hidden="true">*</span></label>
<input id="nl-email" name="email" type="email" required autocomplete="email">
<label class="nl-sub__agree"><input type="checkbox" required> {t('nl_agree')}</label>
<details class="nl-sub__privacy"><summary>{t('nl_privacy_title')}</summary><p>{t('nl_privacy')}</p></details>
<button type="submit" class="nl-sub__submit">{t('nl_submit')}</button>
</form>"""
    return f"""<section class="nl-sub" aria-labelledby="nl-sub-title">
<{'h1' if h1 else 'h2'} id="nl-sub-title">{t('nl_sub_title')}</{'h1' if h1 else 'h2'}>
{form}<a class="more" href="{e(page)}" target="_blank" rel="noopener">{t('nl_sub_link')}<span aria-hidden="true"> ↗</span></a>
</section>"""


def page_newsletter_post(site, post, newer=None, older=None):
    stibee = (f'<p class="nl-origin"><a href="{e(post["stibee"])}" target="_blank" rel="noopener">{e(nl_text(site, "nl_origin"))}<span aria-hidden="true"> ↗</span></a></p>'
              if post["stibee"] else "")
    def step(p, text):
        return f'<a href="/newsletter/{e(p["slug"])}/">{text}</a>' if p and p["slug"] else "<span></span>"
    pager = f'<nav class="nl-pager" aria-label="다른 레터">{step(newer, e(nl_text(site, "nl_newer")))}{step(older, e(nl_text(site, "nl_older")))}</nav>'
    body = f"""<article class="nl-post" data-post="{e(post['slug'])}">
<header class="nl-post__head">
<p class="nl-post__kicker"><a href="/newsletter/">← {e(nl_text(site, "nl_title"))}</a></p>
<h1>{e(post['title'])}</h1>
<p class="nl-post__meta">발송일 <time>{e(_nl_date(post['date']))}</time></p>
</header>
<div class="nl-post__body">
{post['html']}
</div>
<footer class="nl-post__foot">{stibee}{pager}<a class="more" href="/newsletter/">{e(nl_text(site, "nl_to_list"))}</a></footer>
{newsletter_subscribe(site)}
</article>"""
    return layout(site, title=post["title"], body=body, current="newsletter", path=f"/newsletter/{post['slug']}/",
                  description=post["summary"], image=post["image"])


def page_404(site):
    body = f"""<section class="not-found">
<div class="not-found__logo" aria-hidden="true">{LOGO_STATIC}</div>
<h1>페이지를 찾을 수 없습니다</h1>
<a class="more" href="/">처음으로</a>
</section>"""
    if not BASE_PATH:
        # 점검 때 쓰던 미리보기 주소(/preview-…/)로 들어오면 본 사이트의 같은 페이지로 보냅니다
        body += """
<script>
(function () {
  var m = location.pathname.match(/^\\/preview-[^\\/]+(\\/.*)?$/);
  if (m) location.replace((m[1] || '/') + location.search + location.hash);
})();
</script>"""
    return layout(site, title="페이지 없음", body=body, path="/404.html")


def page_en(site, books):
    """해외 출판사·에이전시용 영문 소개 한 장: 로고 모션, 소개, 연락처, 책 목록(원제·저자)."""
    text = site.get("en_text") or (
        "Migan is a publisher based in Seoul.\n"
        "Migan (미간, 眉間) takes its name from the Korean word for the space between the eyebrows. "
        "We believe a good story makes us think rather than handing us answers."
    )
    rows = ([("Email", email_link(site["email"]))] if site.get("email") else []) + social_rows(site, "en")
    contact = f'<div class="en-block"><h2 class="caps-ko">Contact</h2>{contact_table(rows)}</div>' if rows else ""
    items = []
    for b in sorted(books, key=lambda b: str(b.get("pub_date", ""))):
        title = (b.get("original_title") or "").strip()
        if not title:
            continue
        author = names_en(b.get("original_author"), short=True)
        items.append(f'<li><cite>{e(title)}</cite><span class="en-books__author">{e(author)}</span></li>')
    books_html = f'<div class="en-block"><h2 class="caps-ko">Titles</h2><ul class="en-books">{"".join(items)}</ul></div>' if items else ""
    body = f"""<section class="about-motion"><img class="logo-motion" src="/motion/migan-motion-en-red.svg" alt="MIGAN logo" width="875" height="564"></section>
{MOTION_JS}
<section class="about-hero about-hero--solo">
<h1 class="visually-hidden">Migan Press</h1>
<div class="about-hero__right"><div class="prose">{line_paragraphs(text)}</div>
{books_html}
{contact}</div>
</section>"""
    return layout(site, title="Migan Press", body=body, path="/en/", lang="en", description=text)


# 미리보기용: BASE_PATH="/preview-..." 로 빌드하면 모든 내부 링크 앞에 그 주소를 붙이고,
# 검색엔진에 잡히지 않게 막습니다. 평소(본 사이트)에는 비워 둡니다.
BASE_PATH = os.environ.get("BASE_PATH", "").rstrip("/")


def apply_base(html):
    if not BASE_PATH:
        return html
    html = re.sub(r'((?:href|src)=")/(?!/)', rf'\g<1>{BASE_PATH}/', html)
    html = re.sub(r'url\((["\']?)/(?!/)', rf'url(\g<1>{BASE_PATH}/', html)
    html = re.sub(r'<link rel="canonical"[^>]*>', '', html)
    if 'name="robots"' not in html:
        html = html.replace("<head>", '<head>\n<meta name="robots" content="noindex,nofollow">', 1)
    return html


def write(path, html):
    path.parent.mkdir(parents=True, exist_ok=True)
    if path.suffix == ".html":
        html = apply_base(html)
    path.write_text(html, encoding="utf-8")


# ---------- QR 리디렉트 (/q/주소) ----------
# 인쇄물 QR은 miganpress.com/q/주소 를 담고 있습니다. 목적지는 시트 'QR' 탭(주소 | 자리 | 목적지)에서 정합니다.
# data/qr_registry.json 은 인쇄된 주소 목록입니다. 여기 있는 주소는 시트에서 줄이 지워져도 페이지가 남아
# 홈페이지 첫 화면으로 넘어갑니다. 시트에 QR 탭이 없으면 이 파일의 목적지를 씁니다.
QR_REGISTRY = {k: v for k, v in json.loads((ROOT / "data" / "qr_registry.json").read_text(encoding="utf-8")).items()
               if not k.startswith("_")}
QR_FALLBACK = SITE_URL + "/"


def qr_slug(value):
    return re.sub(r"[^a-z0-9-]+", "-", (value or "").strip().lower()).strip("-")


def load_qr(rows):
    """{주소: (자리, 목적지)}. 목적지가 잘못되면 빌드를 멈춰, 이전에 배포된 QR이 그대로 남게 합니다."""
    if rows is None:
        print("시트에 'QR' 탭이 없어 data/qr_registry.json의 목적지를 씁니다.")
        return {k: (v.get("자리", ""), v["목적지"]) for k, v in QR_REGISTRY.items()}
    out = {}
    for n, row in enumerate(records(rows), 2):
        slug = qr_slug(row.get("주소"))
        if not slug:
            continue
        dest = (row.get("목적지") or "").strip()
        if not re.fullmatch(r"https?://\S+", dest):
            raise SystemExit(f"시트 'QR' 탭 {n}행({slug})의 목적지가 비었거나 https://로 시작하지 않습니다: {dest!r}")
        if slug in out:
            raise SystemExit(f"시트 'QR' 탭에 주소 '{slug}'가 두 번 있습니다. 한 줄만 남기세요.")
        out[slug] = ((row.get("자리") or "").strip(), dest)
    for slug, info in QR_REGISTRY.items():
        if slug not in out:
            print(f"주의: 인쇄된 QR '{slug}'({info.get('자리', '')})가 시트에 없어 홈페이지 첫 화면으로 보냅니다.")
            out[slug] = (info.get("자리", ""), QR_FALLBACK)
    for slug in out:
        if slug not in QR_REGISTRY:
            print(f"알림: QR '{slug}'는 data/qr_registry.json에 없습니다. 인쇄했다면 목록에 추가하세요.")
    return out


def page_qr(slug, dest):
    d = e(dest)
    return f"""<!doctype html>
<html lang="ko">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<meta name="robots" content="noindex">
<title>미간</title>
<noscript><meta http-equiv="refresh" content="0;url={d}"></noscript>
<style>
  html,body{{margin:0;height:100%;background:#F7F4ED;color:#050000;font-family:Pretendard,-apple-system,BlinkMacSystemFont,sans-serif}}
  main{{height:100%;display:flex;align-items:center;justify-content:center}}
  a{{color:#6B655A;font-size:14px;text-decoration:none;border-bottom:1px solid #D9D1C1}}
</style>
</head>
<body>
<main><a id="fallback" data-qr="{e(slug)}" href="{d}">미간으로 이동 중…</a></main>
<script src="/q/go.js"></script>
</body>
</html>
"""


def main():
    local = sys.argv[2] if len(sys.argv) > 2 and sys.argv[1] == "--local" else None
    site, books, works, qr_rows = load(local)
    NEWSLETTER_POSTS[:] = sorted(load_posts() + NEWSLETTER_LINKS, key=lambda p: p["date"], reverse=True)
    qr = load_qr(qr_rows)
    if DIST.exists():
        shutil.rmtree(DIST)
    shutil.copytree(STATIC, DIST)
    for b in books:
        b["cover"] = resolve_cover(b, f"book-{b['slug']}")
    nb = next_book(books)
    if nb:
        nb["is_next"] = True   # 표지 목록에서 이 책만 산호색 표지
    for i, w in enumerate(works, 1):
        if not (w.get("cover") or "").strip():
            # 시트 '표지' 칸이 비어 있으면 data/work_covers.json(제목 → 파일)에서 찾습니다
            w["cover"] = WORK_COVERS.get(w.get("title", "").strip(), "")
        w["cover"] = resolve_cover(w, f"work-{i:02d}")
    write(DIST / "index.html", page_home(site, books))
    write(DIST / "books" / "index.html", page_books(site, books))
    for i, book in enumerate(books):
        write(DIST / "books" / book["slug"] / "index.html", page_book(site, books, i))
    write(DIST / "about" / "index.html", page_about(site, works))
    write(DIST / "newsletter" / "index.html", page_newsletter(site, NEWSLETTER_POSTS))
    if NEWSLETTER_POSTS:
        for i, post in enumerate(NEWSLETTER_POSTS):
            if post["slug"]:
                newer = NEWSLETTER_POSTS[i - 1] if i > 0 else None
                older = NEWSLETTER_POSTS[i + 1] if i + 1 < len(NEWSLETTER_POSTS) else None
                write(DIST / "newsletter" / post["slug"] / "index.html", page_newsletter_post(site, post, newer, older))
    write(DIST / "en" / "index.html", page_en(site, books))
    write(DIST / "404.html", page_404(site))
    for slug, (_, dest) in qr.items():
        write(DIST / "q" / f"{slug}.html", page_qr(slug, dest))
    # 검색엔진용: 페이지 목록과 안내 파일
    pages = ["/", "/books/", "/about/", "/en/"] + [f"/books/{b['slug']}/" for b in books]
    pages.append("/newsletter/")
    if NEWSLETTER_POSTS:
        pages += [f"/newsletter/{p['slug']}/" for p in NEWSLETTER_POSTS if p["slug"]]
    urls = "".join(f"<url><loc>{SITE_URL}{p}</loc></url>" for p in pages)
    write(DIST / "sitemap.xml", f'<?xml version="1.0" encoding="UTF-8"?>\n<urlset xmlns="http://www.sitemaps.org/schemas/sitemap/0.9">{urls}</urlset>\n')
    if BASE_PATH:
        (DIST / "sitemap.xml").unlink()
        write(DIST / "robots.txt", "User-agent: *\nDisallow: /\n")
    else:
        # 다음 웹마스터도구 소유확인(PIN) 줄을 함께 둡니다
        write(DIST / "robots.txt", f"User-agent: *\nAllow: /\nSitemap: {SITE_URL}/sitemap.xml\n\n{DAUM_PIN}\n")
    print(f"QR 주소 {len(qr)}개: " + ", ".join(f"{k} → {v[1]}" for k, v in qr.items()))
    print(f"책 {len(books)}권, 만든 책 {len(works)}권으로 사이트를 만들었습니다 -> {DIST}")


if __name__ == "__main__":
    main()
