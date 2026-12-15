# who_moved_my_banner.py
# 2026-12-15  Jonghyun Park w/ Claude  - v1.3: 쿠키 창이 늦게 떠도 닫고(남으면 숨김) 찍는다, 사라진 컴포넌트를 순번 대신 문구로 짚는다,
#                                        같은 site 여러 페이지에서 같은 컴포넌트가 사라지면 메일에 한 건으로 묶는다
# 2026-12-10  Jonghyun Park w/ Claude  - v1.2: EXTRA_URLS 는 TARGET_SITES 밖 site 라도 본다 (전에는 걸러져 빠졌다)
# (이전 버전 이력은 git history / GitHub Releases 참조 - 헤더에는 최근 2개 항목만 남긴다)
r"""
who_moved_my_banner - 캠페인 페이지의 컴포넌트가 조용히 사라지거나 비어 버리면 알린다.

왜: 캠페인 기간 중 한 법인 페이지에서 제품군 컴포넌트가 통째로 빠진 채 며칠 지나간 적이 있다.
    제품이 바뀌는 건 정상 운영이지만, 컴포넌트가 사라지는 건 바로 알아야 한다.

흐름:
  1) 대상 URL 을 모은다 - 일정 워크북(URL_XLSX)의 URL 시트에서 TARGET_SITES 의 올해(TY) 행 + EXTRA_URLS
  2) 페이지를 열어 끝까지 스크롤한 뒤 본문의 컴포넌트 목록을 뽑는다
     - 본문 루트(#content, #container, main)에서 보이는 자식이 3개 이상인 층까지 내려가 그 자식들을 컴포넌트로 본다
     - 감싸기만 하는 래퍼(class 에 wrap, responsivegrid, aem-Grid)는 한 층 더 풀어 본다
     - 컴포넌트 종류 = 첫 class 토큰 (예: pd-g-offer-product-card-list). IGNORE_TYPES 는 뺀다
  3) 처음 보는 URL 은 지금 상태를 기준(baseline)으로 저장만 한다
  4) 기준과 비교해 알린다
     - 사라짐: 종류별 개수가 기준보다 줄었다. 어느 것이 빠졌는지는 기준과 지금의 문구(문구가 없으면 이미지 파일명)를
       맞춰 보고 짝이 없는 기준 컴포넌트로 정한다 (같은 문구 먼저, 남은 것은 가장 비슷한 것끼리)
     - 비어 있음: 위처럼 짝지은 같은 종류인데 이미지와 링크가 0개가 됐거나 높이가 EMPTY_HEIGHT_RATIO 미만으로 줄었다
     - 열기 실패: 페이지가 안 열리거나 컴포넌트를 하나도 못 찾았다
     - 제품, 문구, 이미지가 바뀌는 건 비교하지 않는다
     - 문제가 보이면 페이지를 한 번 더 열어 두 번 다 보일 때만 문제로 친다 (레이지 로딩 오탐 방지)
  5) 새 문제가 있으면 메일 1통 (받는 사람 MAIL_TO, 비우면 나에게만). 같은 문제는 다시 안 보내고, 복구되면 다음 메일에 같이 적는다
     - 같은 site 의 여러 페이지에서 같은 컴포넌트(같은 문구)가 같은 상태면 한 건으로 묶고 페이지 목록을 붙인다
     - 문제 페이지는 전체 캡처를 남겨 메일에 첨부한다 (묶인 건은 첫 페이지 1장)
     - 쿠키 동의 창은 뜰 때까지 COOKIE_WAIT_MS 기다려 닫고, 그래도 남으면 캡처 전에 COOKIE_HIDE_CSS 로 숨긴다
     - 본문에 기준 때 컴포넌트 캡처와 지금 캡처를 나란히 넣는다 (사라짐은 기준 캡처만)
       기준 캡처는 기준을 잡을 때 컴포넌트마다 한 번 찍어 output/baseline_shots 에 둔다
  6) 기준 갱신: 개수가 늘어난 종류는 새 상태를 기준으로 받아들인다. 줄어든 종류는 기준을 그대로 둔다

실행:
  python who_moved_my_banner.py                 # 전체 확인 + 메일
  python who_moved_my_banner.py --no-mail       # 메일 없이 결과만
  python who_moved_my_banner.py --sites uk,au   # 일부 site 만
  python who_moved_my_banner.py --rebaseline uk # 이 site(또는 URL 일부)의 기준을 지금 상태로 다시 잡기
  python who_moved_my_banner.py --resend de     # 이 site 의 남아 있는 문제를 다시 메일로 ([재발송])
  python who_moved_my_banner.py --list          # 대상 URL 만 출력
"""
from __future__ import annotations

import argparse
import json
import logging
import re
import sys
import time
from concurrent.futures import ThreadPoolExecutor
from datetime import datetime
from pathlib import Path

# ════════════════════════════════════════════════════════════════════
# 사용자가 바꿔야 하는 부분
# ════════════════════════════════════════════════════════════════════

# ─── 캠페인 ────────────────────────────────────────────────────────
CAMPAIGN_TAG: str = "CAMPAIGN"     # 메일 제목, 캡처 파일명에 붙는 꼬리표

# ─── 대상 URL ──────────────────────────────────────────────────────
# 일정 워크북의 URL 시트에서 올해 행만 읽는다. 비우면(None) 워크북을 안 읽고 EXTRA_URLS 만 본다.
URL_XLSX: Path | None = None   # 예: Path(r"C:\path\to\campaign_schedule.xlsx")
URL_SHEET: str = "URLS"
URL_FIRST_ROW: int = 2
URL_COL_YEAR, URL_COL_SITE, URL_COL_URL = 2, 3, 4     # B=This/Last Year, C=site_code, D=url (1부터)
URL_YEAR_SKIP: str = "LY"                               # 이 값인 행(작년)은 뺀다
# 볼 site (우선순위 높은 국가). 빈 리스트면 시트의 모든 site
TARGET_SITES: list[str] = ["uk", "us", "au"]
# 워크북 밖에서 더 볼 URL [(site, url)] / 뺄 URL (부분일치)
EXTRA_URLS: list[tuple[str, str]] = [("uk", "https://www.example.com/uk/offer/campaign/")]
EXCLUDE_URLS: list[str] = []

# ─── 판정 ──────────────────────────────────────────────────────────
# 컴포넌트로 치지 않을 종류 (여백, 숨은 시스템 요소)
IGNORE_TYPES: list[str] = ["cm-g-blank-space", "blank-space", "iparsys", "floating-sticky"]
MIN_COMPONENT_HEIGHT: int = 40          # 이보다 낮은 요소는 컴포넌트로 안 본다 (px)
EMPTY_HEIGHT_RATIO: float = 0.3         # 기준 높이의 이 비율 미만으로 줄면 '비어 있음'
EMPTY_MIN_BASE_HEIGHT: int = 200        # 기준 높이가 이보다 낮은 컴포넌트(제목 줄 등)는 높이로 판정하지 않는다
MOSTLY_GONE_RATIO: float = 0.5          # 컴포넌트가 기준의 이 비율 미만만 잡히면 '대부분 사라짐(로드 실패 가능)'

# ─── 메일 ──────────────────────────────────────────────────────────
MAIL_ON_ISSUE: bool = True
MAIL_TO: str = ""                       # 비우면 Outlook 기본 계정 = 나에게만
MAIL_SUBJECT_PREFIX: str = f"[who_moved_my_banner][{CAMPAIGN_TAG}]"
# 받은 알림 메일을 옮길 폴더 - 받은편지함 기준 하위 경로("/" 구분). 없으면 만든다. 비우면 안 옮긴다.
# 제목이 MAIL_SUBJECT_PREFIX 로 시작하는 메일만 옮기므로 promo 알림과 섞이지 않는다.
MAIL_MOVE_TO_FOLDER: str = f"Alerts/{CAMPAIGN_TAG} component changes"
MAIL_MOVE_WAIT_SEC: int = 300           # 보낸 메일이 받은편지함에 도착하기를 기다리는 상한(초). 못 오면 다음 실행 때 옮긴다
MAIL_ATTACH_SHOTS: bool = True          # 문제 페이지 전체 캡처 첨부
SHOT_JPEG_QUALITY: int = 60
COMP_SHOTS: bool = True                 # 컴포넌트 캡처 (기준 / 지금 비교 이미지)
COMP_SHOT_MAX_HEIGHT: int = 1500        # 컴포넌트 캡처는 위에서 이 높이까지만 (px)
COMP_SHOT_TIMEOUT_MS: int = 15_000
COMPARE_IMAGE_WIDTH: int = 420          # 메일 본문 비교 이미지 폭 (px)
COMPARE_MAX_GONE_SHOTS: int = 3         # 사라짐 1건당 보여줄 기준 캡처 수

# ─── 브라우저 ──────────────────────────────────────────────────────
MAX_WORKERS: int = 3
BROWSER_HEADLESS: bool = True
BROWSER_CHANNEL: str | None = "chrome"  # None 이면 Playwright 번들 Chromium
BROWSER_TIMEOUT_MS: int = 60_000
BROWSER_LOCALE: str = "en-US"
BROWSER_USER_AGENT: str | None = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
    "(KHTML, like Gecko) Chrome/135.0.0.0 Safari/537.36"
)
BROWSER_VIEWPORT: dict = {"width": 1440, "height": 900}
SCROLL_STEPS: int = 40                  # 끝까지 스크롤하며 레이지 로딩을 띄운다
SCROLL_STEP_PX: int = 1200
SCROLL_WAIT_MS: int = 250
SETTLE_MS: int = 2_000
COOKIE_CONSENT_SELECTORS: list[str] = ["#truste-consent-button", ".cookie-bar [an-ac='cookie bar:accept']"]
COOKIE_WAIT_MS: int = 8_000             # 쿠키 창이 늦게 뜨는 site(fr 등)를 위해 이만큼 기다린다. 안 뜨는 site 는 이만큼 더 걸린다
# 닫기에 실패해도 캡처에 안 찍히도록 캡처 직전에 숨길 쿠키 창 요소
COOKIE_HIDE_CSS: str = ("#consent_blackbar, #truste-consent-track, .truste_overlay, .truste_box_overlay, "
                        ".truste-consent-content, .cookie-bar { display: none !important; }")

# ─── 출력 ──────────────────────────────────────────────────────────
SCRIPT_DIR = Path(__file__).resolve().parent
OUTPUT_DIR: Path = SCRIPT_DIR / "output"
BASELINE_JSON: str = "_baseline.json"
ALERT_STATE_JSON: str = "_alert_state.json"
HISTORY_CSV: str = "_history.csv"
RUN_LOG: str = "_run_latest.log"
SHOT_SUBDIR: str = "shots"
BASELINE_SHOT_SUBDIR: str = "baseline_shots"

# ─── Outlook 연결 ──────────────────────────────────────────────────
# 새 Outlook(olk.exe)은 COM 을 지원하지 않아 창 없는 클래식 OUTLOOK.EXE(-Embedding)를 띄워 쓴다.
# 이게 멈추면 Dispatch 가 끝없이 기다리므로 별도 프로세스로 먼저 응답을 확인하고,
# 시간 안에 답이 없으면 창 없는 OUTLOOK.EXE 만 종료 후 재시도한다. 클래식 Outlook 만 쓰는 PC 에서도 그대로 동작한다.
OUTLOOK_PROBE_TIMEOUT_SEC = 180
OUTLOOK_RESTART_WAIT_SEC = 15

# ════════════════════════════════════════════════════════════════════
# 내부 사용
# ════════════════════════════════════════════════════════════════════
logger = logging.getLogger("who_moved_my_banner")
_OL_MAIL_ITEM = 0
_OL_FOLDER_INBOX = 6
_MAIL_MOVE_SCAN_LIMIT = 200     # 받은편지함에서 최근 몇 통까지 볼지
_MAIL_MOVE_POLL_SEC = 5
_MAPI_ATTACH_CONTENT_ID = "http://schemas.microsoft.com/mapi/proptag/0x3712001F"
_COMP_ATTR = "data-wmmb-i"      # 컴포넌트 캡처용으로 요소에 붙이는 순번 속성

# 순번 속성이 붙은 컴포넌트의 페이지 좌표. 반환: {x, y, w, h} 또는 null
_RECT_JS = r"""
(sel) => {
  const el = document.querySelector(sel);
  if (!el) return null;
  const r = el.getBoundingClientRect();
  return {x: Math.max(0, r.left + window.scrollX), y: Math.max(0, r.top + window.scrollY),
          w: Math.round(r.width), h: Math.round(r.height)};
}
"""

# 본문 컴포넌트 목록을 뽑는 JS. 반환: [{type, h, imgs, links, text}]
_COMPONENTS_JS = r"""
(cfg) => {
  const H = el => el.getBoundingClientRect().height;
  const SKIP_TAG = ['SCRIPT','STYLE','NOSCRIPT','HEADER','FOOTER','NAV','IFRAME'];
  const SKIP_RE = /(^|[\s_-])(gnb|footer|header|breadcrumb|cookie|truste|chatbot|floating|fab)([\s_-]|$)/i;
  const ignore = new Set(cfg.ignore);
  const typeOf = el => {
    const c = (el.className || '').toString().trim().split(/\s+/)[0];
    return c || (el.id ? '#' + el.id : el.tagName.toLowerCase());
  };
  const vis = el => [...el.children].filter(c => H(c) >= cfg.minH && !SKIP_TAG.includes(c.tagName)
      && !SKIP_RE.test(((c.className || '').toString()) + ' ' + (c.id || '')));
  let root = document.querySelector('#content') || document.querySelector('#container')
          || document.querySelector('main') || document.body;
  for (let i = 0; i < 30; i++) {
    const v = vis(root);
    if (v.length >= 3 || !v.length) break;
    root = v.sort((a, b) => H(b) - H(a))[0];
  }
  const WRAP_RE = /(wrap|responsivegrid|aem-Grid$)/i;
  let items = [];
  for (const el of vis(root)) {
    const t = typeOf(el);
    const inner = vis(el);
    if (WRAP_RE.test(t) && !/^[a-z]{2}-g-/.test(t) && inner.length >= 2) items.push(...inner);
    else items.push(el);
  }
  items = items.filter(el => !ignore.has(typeOf(el)));
  items.forEach((el, i) => el.setAttribute(cfg.attr, String(i)));
  return items.map(el => ({
    type: typeOf(el), h: Math.round(H(el)),
    imgs: el.querySelectorAll('img, picture, video').length,
    links: el.querySelectorAll('a, button').length,
    text: (el.innerText || '').trim().replace(/\s+/g, ' ').slice(0, 80),
    img: (() => { const m = el.querySelector('img');
                  const s = m ? (m.currentSrc || m.src || '') : '';
                  return s.split('?')[0].split('/').pop().slice(0, 80); })(),
  }));
}
"""


# ─── 대상 URL ──────────────────────────────────────────────────────

def load_targets(sites_filter: list[str] | None) -> list[tuple[str, str]]:
    rows: list[tuple[str, str]] = []
    if URL_XLSX:
        import openpyxl
        wb = openpyxl.load_workbook(URL_XLSX, read_only=True, data_only=True)
        try:
            ws = wb[URL_SHEET]
            for r in ws.iter_rows(min_row=URL_FIRST_ROW, values_only=True):
                year = r[URL_COL_YEAR - 1] if len(r) >= URL_COL_YEAR else None
                site = r[URL_COL_SITE - 1] if len(r) >= URL_COL_SITE else None
                url = r[URL_COL_URL - 1] if len(r) >= URL_COL_URL else None
                if not site or not url or str(year).strip() == URL_YEAR_SKIP:
                    continue
                rows.append((str(site).strip().lower(), str(url).strip()))
        finally:
            wb.close()
    # EXTRA_URLS 는 TARGET_SITES 밖 site 라도 본다 (--sites 를 줬을 때만 그 site 로 거른다)
    rows = [(s, u, False) for s, u in rows] + [(s.lower(), u, True) for s, u in EXTRA_URLS]
    want = [s.lower() for s in (sites_filter or TARGET_SITES)]
    seen, out = set(), []
    for site, url, extra in rows:
        if want and site not in want and not (extra and not sites_filter):
            continue
        if not url.lower().startswith("http") or any(x in url for x in EXCLUDE_URLS):
            continue
        key = url.lower().rstrip("/")
        if key in seen:
            continue
        seen.add(key)
        out.append((site, url))
    return out


# ─── 페이지 관찰 ───────────────────────────────────────────────────

def _url_key(url: str) -> str:
    import hashlib
    return hashlib.md5(url.lower().rstrip("/").encode("utf-8")).hexdigest()[:10]


def _capture_components(page, comps: list[dict], comp_dir: Path, prefix: str) -> None:
    """컴포넌트마다 캡처해 c['shot'] 에 OUTPUT_DIR 기준 상대경로를 넣는다. 실패하면 빈 문자열 (다시 시도하지 않는다)."""
    comp_dir.mkdir(parents=True, exist_ok=True)
    for i, c in enumerate(comps):
        c["shot"] = ""
        try:
            r = page.evaluate(_RECT_JS, f'[{_COMP_ATTR}="{i}"]')
            if not r or r["w"] < 1 or r["h"] < 1:
                continue
            p = comp_dir / f"{prefix}_{i:02d}_{re.sub(r'[^A-Za-z0-9_-]', '', c['type'])[:40]}.jpg"
            page.screenshot(path=str(p), type="jpeg", quality=SHOT_JPEG_QUALITY, full_page=True,
                            timeout=COMP_SHOT_TIMEOUT_MS,
                            clip={"x": r["x"], "y": r["y"], "width": r["w"], "height": min(r["h"], COMP_SHOT_MAX_HEIGHT)})
            c["shot"] = p.relative_to(OUTPUT_DIR).as_posix()
        except Exception as e:
            logger.debug("컴포넌트 캡처 실패 %s: %s", c.get("type"), e)


def _accept_cookies(page, wait_ms: int) -> bool:
    """쿠키 동의 버튼을 누른다. wait_ms > 0 이면 버튼이 뜰 때까지 그만큼 기다린다 (fr 은 로드 뒤 늦게 뜬다)."""
    if not COOKIE_CONSENT_SELECTORS:
        return False
    loc = page.locator(", ".join(COOKIE_CONSENT_SELECTORS)).first
    try:
        if wait_ms > 0:
            loc.wait_for(state="visible", timeout=wait_ms)
        elif not loc.is_visible():
            return False
        loc.click(timeout=3_000)
        page.wait_for_timeout(500)
        return True
    except Exception:
        return False


def _open_and_read(browser, url: str, shot: Path | None = None,
                   comp_dir: Path | None = None, comp_prefix: str = "") -> list[dict]:
    kwargs = {"locale": BROWSER_LOCALE, "viewport": BROWSER_VIEWPORT}
    if BROWSER_USER_AGENT:
        kwargs["user_agent"] = BROWSER_USER_AGENT
    ctx = browser.new_context(**kwargs)
    ctx.set_default_timeout(BROWSER_TIMEOUT_MS)
    try:
        page = ctx.new_page()
        resp = page.goto(url, wait_until="load")
        if resp is not None and resp.status >= 400:
            raise RuntimeError(f"HTTP {resp.status}")
        _accept_cookies(page, COOKIE_WAIT_MS)
        for _ in range(SCROLL_STEPS):
            page.mouse.wheel(0, SCROLL_STEP_PX)
            page.wait_for_timeout(SCROLL_WAIT_MS)
        page.wait_for_timeout(SETTLE_MS)
        _accept_cookies(page, 0)        # 스크롤 중에 뒤늦게 뜬 경우
        if COOKIE_HIDE_CSS:
            try:
                page.add_style_tag(content=COOKIE_HIDE_CSS)
            except Exception:
                pass
        comps = page.evaluate(_COMPONENTS_JS, {"ignore": IGNORE_TYPES, "minH": MIN_COMPONENT_HEIGHT,
                                               "attr": _COMP_ATTR})
        if comp_dir is not None and COMP_SHOTS:
            _capture_components(page, comps, comp_dir, comp_prefix)
        if shot is not None:
            shot.parent.mkdir(parents=True, exist_ok=True)
            page.screenshot(path=str(shot), full_page=True, type="jpeg", quality=SHOT_JPEG_QUALITY)
        return comps
    finally:
        ctx.close()


def compare(base: list[dict], now: list[dict]) -> list[dict]:
    """기준과 지금을 비교해 문제 목록을 만든다. 문제 = {kind, type, n, detail}"""
    issues: list[dict] = []
    if not now:
        return [{"kind": "열기 실패", "type": "-", "n": 0, "detail": "컴포넌트를 하나도 못 찾음"}]
    by_b: dict[str, list[dict]] = {}
    by_n: dict[str, list[dict]] = {}
    for c in base:
        by_b.setdefault(c["type"], []).append(c)
    for c in now:
        by_n.setdefault(c["type"], []).append(c)
    if len(now) < len(base) * MOSTLY_GONE_RATIO:
        issues.append({"kind": "대부분 사라짐", "type": "-", "n": len(base) - len(now),
                       "detail": f"기준 {len(base)}개 중 {len(now)}개만 보임 (로드 실패일 수도 있음)"})
    for t, bl in by_b.items():
        nl = by_n.get(t, [])
        pairs, gone, _ = _match(bl, nl)
        if len(nl) < len(bl):
            issues.append({"kind": "사라짐", "type": t, "n": len(bl) - len(nl),
                           "detail": f"{len(bl)}개 → {len(nl)}개. 사라진 것: "
                                     + " / ".join(_label(g)[:50] for g in gone[:3]),
                           "sig": " / ".join(_sig(g) for g in gone),
                           "base_shots": [g["shot"] for g in gone[:COMPARE_MAX_GONE_SHOTS] if g.get("shot")],
                           "now_shot": ""})
        for b, n, i in pairs:
            empty_items = (b["imgs"] + b["links"]) > 0 and (n["imgs"] + n["links"]) == 0
            shrunk = b["h"] >= EMPTY_MIN_BASE_HEIGHT and n["h"] < b["h"] * EMPTY_HEIGHT_RATIO
            if empty_items or shrunk:
                why = "이미지·링크 0개" if empty_items else f"높이 {b['h']} → {n['h']}px"
                issues.append({"kind": "비어 있음", "type": t, "n": i,
                               "detail": f"{i}번째, {why}. 기준 때 내용: {_label(b)[:60]}",
                               "sig": _sig(b),
                               "base_shots": [b["shot"]] if b.get("shot") else [],
                               "now_shot": n.get("shot") or ""})
    return issues


def _sig(c: dict) -> str:
    """컴포넌트를 알아보는 표식 = 문구. 문구가 없으면(이미지 배너) 첫 이미지 파일명."""
    text = (c.get("text") or "").strip()
    return text if text else "img:" + (c.get("img") or "")


def _label(c: dict) -> str:
    text = (c.get("text") or "").strip()
    if text:
        return text
    return f"(글자 없음, 이미지 {c['img']})" if c.get("img") else "(글자 없음)"


def _match(bl: list[dict], nl: list[dict]) -> tuple[list[tuple[dict, dict, int]], list[dict], list[dict]]:
    """같은 종류의 기준(bl)과 지금(nl) 컴포넌트를 짝짓는다. 같은 표식 먼저, 남은 것은 가장 비슷한 것끼리.
    반환: [(기준, 지금, 기준 순번 1부터)], 짝 없는 기준(= 사라진 것), 짝 없는 지금(= 새로 생긴 것)"""
    from difflib import SequenceMatcher
    ub, un = list(range(len(bl))), list(range(len(nl)))
    pairs: list[tuple[int, int]] = []
    for i in list(ub):
        for j in un:
            if _sig(bl[i]) == _sig(nl[j]):
                pairs.append((i, j))
                ub.remove(i)
                un.remove(j)
                break
    cand = sorted(((SequenceMatcher(None, _sig(bl[i]), _sig(nl[j])).ratio(), -abs(i - j), i, j)
                   for i in ub for j in un), reverse=True)
    for _, _, i, j in cand:
        if i in ub and j in un:
            pairs.append((i, j))
            ub.remove(i)
            un.remove(j)
    pairs.sort()
    return [(bl[i], nl[j], i + 1) for i, j in pairs], [bl[i] for i in ub], [nl[j] for j in un]


def issue_key(url: str, it: dict) -> str:
    return f"{url}|{it['kind']}|{it['type']}|{it['n']}"


def merge_baseline(base: list[dict], now: list[dict]) -> list[dict]:
    """개수가 같거나 늘어난 종류는 지금 상태로 바꾸고, 줄어든 종류는 기준을 그대로 둔다. 순서는 지금 페이지 순서."""
    by_b: dict[str, list[dict]] = {}
    by_n: dict[str, list[dict]] = {}
    for c in base:
        by_b.setdefault(c["type"], []).append(c)
    for c in now:
        by_n.setdefault(c["type"], []).append(c)
    keep_now = {t for t, nl in by_n.items() if len(nl) >= len(by_b.get(t, []))}
    # 기준 캡처는 처음 찍은 것을 유지한다 (같은 종류에서 _match 로 짝지은 것). 기준에 없으면 이번에 찍은 것
    # (전에는 순번으로 짝지어, 중간에 새 컴포넌트가 끼면 캡처가 다른 컴포넌트에 붙었다)
    for t in keep_now:
        for b, n, _ in _match(by_b.get(t, []), by_n[t])[0]:
            if b.get("shot") or ("shot" in b and "shot" not in n):
                n["shot"] = b["shot"]
    out = [c for c in now if c["type"] in keep_now]
    out += [c for t, bl in by_b.items() if t not in keep_now for c in bl]
    return out


# ─── 상태 파일 ─────────────────────────────────────────────────────

def _load_json(name: str) -> dict:
    p = OUTPUT_DIR / name
    if p.exists():
        try:
            return json.loads(p.read_text(encoding="utf-8"))
        except Exception:
            logger.warning("⚠️ %s 를 읽지 못해 빈 상태로 시작", name)
    return {}


def _save_json(name: str, data: dict) -> None:
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    tmp = OUTPUT_DIR / (name + ".tmp")
    tmp.write_text(json.dumps(data, ensure_ascii=False, indent=1), encoding="utf-8")
    tmp.replace(OUTPUT_DIR / name)


def _prune_baseline_shots(baseline: dict) -> None:
    """기준에서 더 이상 가리키지 않는 기준 캡처(기준을 다시 잡아 바뀐 것 등)를 지운다."""
    root = OUTPUT_DIR / BASELINE_SHOT_SUBDIR
    if not root.exists():
        return
    used = {c.get("shot") for v in baseline.values() for c in v.get("components", []) if c.get("shot")}
    removed = 0
    for p in root.rglob("*.jpg"):
        if p.relative_to(OUTPUT_DIR).as_posix() not in used:
            try:
                p.unlink()
                removed += 1
            except OSError:
                pass
    if removed:
        logger.info("🧹 쓰지 않는 기준 캡처 %d장 삭제", removed)


def _append_history(rows: list[list[str]]) -> None:
    p = OUTPUT_DIR / HISTORY_CSV
    new = not p.exists()
    import csv
    with p.open("a", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f)
        if new:
            w.writerow(["run_at", "site", "url", "components", "kind", "type", "n", "detail"])
        w.writerows(rows)


# ─── 메일 ──────────────────────────────────────────────────────────

def _outlook_app():
    import subprocess, sys as _sys, time as _time, win32com.client as _w
    exe = _sys.executable
    if exe.lower().endswith("pythonw.exe"):
        exe = exe[:-len("pythonw.exe")] + "python.exe"
    probe = ('import win32com.client as w; '
             'print(w.Dispatch("Outlook.Application").GetNamespace("MAPI").GetDefaultFolder(6).Name)')
    for attempt in (1, 2):
        try:
            r = subprocess.run([exe, "-c", probe], timeout=OUTLOOK_PROBE_TIMEOUT_SEC,
                               capture_output=True, creationflags=0x08000000)
            if r.returncode == 0 and r.stdout.strip():
                return _w.Dispatch("Outlook.Application")
            reason = "오류: " + r.stderr.decode("utf-8", "replace").strip()[-200:]
        except subprocess.TimeoutExpired:
            reason = f"{OUTLOOK_PROBE_TIMEOUT_SEC}초 응답 없음"
        logger.warning("⚠ Outlook 확인 실패 (%d회차, %s) → 창 없는 OUTLOOK.EXE 재시작", attempt, reason)
        ps = ("Get-CimInstance Win32_Process -Filter \"Name='OUTLOOK.EXE'\" | "
              "Where-Object { $_.CommandLine -match '-Embedding' } | "
              "ForEach-Object { Stop-Process -Id $_.ProcessId -Force }")
        subprocess.run(["powershell", "-NoProfile", "-Command", ps],
                       capture_output=True, timeout=60, creationflags=0x08000000)
        _time.sleep(OUTLOOK_RESTART_WAIT_SEC)
    raise RuntimeError("Outlook 연결 실패: 창 없는 OUTLOOK.EXE 를 재시작해도 응답 없음")


def _self_address(ns) -> str:
    user = ns.CurrentUser
    try:
        ex = user.AddressEntry.GetExchangeUser()
        if ex is not None and ex.PrimarySmtpAddress:
            return ex.PrimarySmtpAddress
    except Exception:
        pass
    return user.Address


def _group_rows(rows: list[dict]) -> list[dict]:
    """같은 site 에서 같은 상태, 같은 종류, 같은 표식(sig)인 문제를 한 건으로 묶는다. 묶인 페이지는 urls, 페이지 캡처는 shots.
    sig 가 없는 문제(열기 실패, v1.3 전에 저장된 알림)는 묶지 않는다."""
    groups: dict[tuple, dict] = {}
    for r in sorted(rows, key=lambda x: (x["site"], x["url"])):
        k = (r["site"], r["kind"], r["type"], r.get("sig") or "\0" + r["url"])
        g = groups.get(k)
        if g is None:
            groups[k] = g = {**r, "urls": [], "page_shots": []}
        elif not g.get("base_shots") and r.get("base_shots"):
            g["base_shots"] = r["base_shots"]
        g["urls"].append(r["url"])
        if r.get("page_shot"):
            g["page_shots"].append(r["page_shot"])
    return list(groups.values())


def _pages_html(g: dict) -> str:
    import html as _h
    links = "<br>".join(f'<a href="{_h.escape(u)}">{_h.escape(u)}</a>' for u in g["urls"])
    return (f"<b>{len(g['urls'])}개 페이지</b><br>" if len(g["urls"]) > 1 else "") + links


def _compare_html(rows: list[dict], images: list[tuple[str, Path]]) -> str:
    """새 문제마다 기준 캡처 / 지금 캡처를 나란히. images 에 (cid, 경로) 를 채운다."""
    import html as _h
    esc = _h.escape

    def img(rel: str) -> str:
        p = OUTPUT_DIR / rel
        if not rel or not p.exists():
            return ""
        cid = f"wmmb{len(images)}"
        images.append((cid, p))
        return f'<img src="cid:{cid}" width="{COMPARE_IMAGE_WIDTH}" style="border:1px solid #ccc">'

    out = []
    for r in rows:
        base_imgs = "<br>".join(x for x in (img(s) for s in r.get("base_shots") or []) if x)
        now_img = img(r.get("now_shot") or "")
        if not base_imgs and not now_img and r["kind"] not in ("사라짐", "비어 있음"):
            continue
        left = base_imgs or '<span style="color:#999">기준 캡처 없음 (캡처 기능 추가 전에 잡힌 기준)</span>'
        right = now_img or ('<span style="color:#c00">사라짐</span>' if r["kind"] == "사라짐"
                            else '<span style="color:#999">캡처 없음</span>')
        out.append(f'<p style="margin:14px 0 4px"><b>{esc(r["site"])}</b> · {esc(r["kind"])} · '
                   f'<code>{esc(r["type"])}</code><br>{_pages_html(r)}</p>'
                   '<table style="border-collapse:collapse;font-size:9pt" border="1" cellpadding="4">'
                   '<tr style="background:#eee"><th>기준</th><th>지금</th></tr>'
                   f'<tr><td valign="top">{left}</td><td valign="top">{right}</td></tr></table>')
    if not out:
        return ""
    return '<p style="margin-top:18px"><b>기준 / 지금 비교</b></p>' + "".join(out)


def _mail_html(new: list[dict], still: list[dict], recovered: list[dict],
               images: list[tuple[str, Path]] | None = None) -> str:
    import html as _h
    esc = _h.escape

    def table(rows: list[dict]) -> str:
        out = ['<table style="border-collapse:collapse;font-size:10pt" border="1" cellpadding="4">'
               '<tr style="background:#eee"><th>site</th><th>페이지</th><th>상태</th><th>컴포넌트</th><th>내용</th></tr>']
        for r in rows:
            out.append(f'<tr><td>{esc(r["site"])}</td><td>{_pages_html(r)}</td>'
                       f'<td><b>{esc(r["kind"])}</b></td><td>{esc(r["type"])}</td><td>{esc(r["detail"])}</td></tr>')
        out.append("</table>")
        return "".join(out)

    new, still, recovered = _group_rows(new), _group_rows(still), _group_rows(recovered)
    parts = ['<div style="font-family:Malgun Gothic,Arial;font-size:10.5pt">']
    if new:
        parts.append(f"<p><b>새로 발견 {len(new)}건</b></p>" + table(new))
        if images is not None and COMP_SHOTS:
            parts.append(_compare_html(new, images))
    if recovered:
        parts.append(f"<p><b>복구됨 {len(recovered)}건</b></p>" + table(recovered))
    if still:
        parts.append(f'<p style="color:#666">계속 문제 {len(still)}건 (이미 알림)</p>' + table(still))
    parts.append('<p style="color:#888;margin-top:16px">제품, 문구가 바뀐 건 알리지 않습니다. 의도된 변경이면 '
                 '<code>python who_moved_my_banner.py --rebaseline &lt;site&gt;</code> 로 기준을 다시 잡으세요.</p></div>')
    return "".join(parts)


def send_mail(new: list[dict], still: list[dict], recovered: list[dict], subject_tag: str = "") -> bool:
    try:
        outlook = _outlook_app()
        ns = outlook.GetNamespace("MAPI")
        mail = outlook.CreateItem(_OL_MAIL_ITEM)
        mail.To = MAIL_TO.strip() or _self_address(ns)
        sites = sorted({r["site"] for r in new + recovered})
        g_new, g_rec = _group_rows(new), _group_rows(recovered)
        head = []
        if new:
            head.append(f"새 문제 {len(g_new)}")
        if recovered:
            head.append(f"복구 {len(g_rec)}")
        # 묶인 건은 첫 페이지 캡처 1장만 첨부한다
        shots: list[Path] = []
        for g in g_new:
            if g["page_shots"] and Path(g["page_shots"][0]) not in shots:
                shots.append(Path(g["page_shots"][0]))
        subject = (f"{MAIL_SUBJECT_PREFIX}{subject_tag} {datetime.now():%m-%d %H:%M} "
                   f"{', '.join(head)} ({', '.join(sites)})")
        mail.Subject = subject
        images: list[tuple[str, Path]] = []
        mail.HTMLBody = _mail_html(new, still, recovered, images)
        for cid, path in images:
            inline = mail.Attachments.Add(str(path))
            inline.PropertyAccessor.SetProperty(_MAPI_ATTACH_CONTENT_ID, cid)
        if MAIL_ATTACH_SHOTS:
            for s in shots:
                if s.exists():
                    mail.Attachments.Add(str(s))
        mail.Send()
        # Send() 뒤에는 mail 객체를 읽지 않는다 (보낸편지함으로 옮겨져 '항목이 삭제되었거나 옮겨졌습니다' 가 난다)
        logger.info("📧 메일 발송: %s", subject)
        return True
    except Exception as e:
        logger.warning("⚠️ 메일 발송 실패: %s", str(e).splitlines()[0][:200] if str(e) else type(e).__name__)
        return False


def move_alert_mails(wait_sec: int = 0) -> int:
    """받은편지함의 알림 메일(제목이 MAIL_SUBJECT_PREFIX 로 시작)을 MAIL_MOVE_TO_FOLDER 로 옮긴다.
    wait_sec > 0 이면 방금 보낸 메일이 도착할 때까지 그만큼 기다린다."""
    names = [n.strip() for n in MAIL_MOVE_TO_FOLDER.split("/") if n.strip()]
    if not names:
        return 0
    try:
        ns = _outlook_app().GetNamespace("MAPI")
        inbox = ns.GetDefaultFolder(_OL_FOLDER_INBOX)
        target = inbox
        for name in names:
            try:
                target = target.Folders.Item(name)
            except Exception:
                target = target.Folders.Add(name)
        deadline = time.monotonic() + max(0, wait_sec)
        moved = 0
        while True:
            items = inbox.Items
            items.Sort("[ReceivedTime]", True)
            found = []
            item = items.GetFirst()
            for _ in range(_MAIL_MOVE_SCAN_LIMIT):
                if item is None:
                    break
                try:
                    if str(item.Subject or "").startswith(MAIL_SUBJECT_PREFIX):
                        found.append(item)
                except Exception:
                    pass
                item = items.GetNext()
            for item in found:          # 다 찾은 뒤에 옮긴다 (도는 중에 옮기면 순서가 틀어진다)
                item.Move(target)
                moved += 1
            if moved or time.monotonic() >= deadline:
                break
            time.sleep(_MAIL_MOVE_POLL_SEC)
        if moved:
            logger.info("📁 알림 메일 %d통을 '%s' 폴더로 옮김", moved, "/".join(names))
        return moved
    except Exception as e:
        logger.warning("⚠️ 알림 메일 폴더 이동 실패: %s", str(e).splitlines()[0][:200] if str(e) else type(e).__name__)
        return 0


# ─── 실행 ──────────────────────────────────────────────────────────

def check_one(browser, site: str, url: str, base: list[dict] | None, stamp: str) -> dict:
    res = {"site": site, "url": url, "now": None, "issues": [], "shot": None, "error": ""}
    # 기준 캡처가 없는 컴포넌트가 있으면 이번에 컴포넌트마다 찍어 둔다 (기준 첫 저장, 기능 추가 직후 1회)
    need_comp_shots = COMP_SHOTS and (base is None or any("shot" not in c for c in base))
    ukey = _url_key(url)
    try:
        now = _open_and_read(browser, url,
                             comp_dir=OUTPUT_DIR / BASELINE_SHOT_SUBDIR / ukey if need_comp_shots else None,
                             comp_prefix=stamp)
    except Exception as e:
        now, res["error"] = [], str(e).splitlines()[0][:150]
    issues = compare(base, now) if base is not None else ([] if now else
                                                         [{"kind": "열기 실패", "type": "-", "n": 0, "detail": res["error"] or "컴포넌트 0개"}])
    if issues:
        # 한 번 더 열어 두 번 다 보이는 문제만 남긴다 (+ 전체 캡처, 지금 컴포넌트 캡처)
        shot = OUTPUT_DIR / SHOT_SUBDIR / f"{CAMPAIGN_TAG}_{site}_{stamp}_{ukey[:4]}.jpg"
        try:
            now2 = _open_and_read(browser, url, shot, comp_dir=OUTPUT_DIR / SHOT_SUBDIR / f"{stamp}_{ukey}",
                                  comp_prefix=site)
            res["error"] = ""
        except Exception as e:
            now2, res["error"] = [], str(e).splitlines()[0][:150]
        issues2 = compare(base, now2) if base is not None else ([] if now2 else issues)
        keys1 = {issue_key(url, i) for i in issues}
        # 두 번째 결과를 쓴다 (지금 컴포넌트 캡처가 여기에만 있다)
        issues = [i for i in issues2 if issue_key(url, i) in keys1]
        if len(now2) > len(now):
            now = now2
        res["shot"] = shot if issues and shot.exists() else None
    if res["error"]:
        for i in issues:
            if i["kind"] == "열기 실패":
                i["detail"] = res["error"]
    res["now"], res["issues"] = now, issues
    return res


def run(sites_filter: list[str] | None, mail: bool, rebaseline: str | None, resend: str | None = None) -> int:
    from playwright.sync_api import sync_playwright

    targets = load_targets(sites_filter)
    if not targets:
        logger.info("대상 URL 이 없습니다.")
        return 0
    baseline = _load_json(BASELINE_JSON)
    alerts = _load_json(ALERT_STATE_JSON)
    if resend:
        # 이미 알린 문제를 '새 문제' 로 다시 다뤄 한 번 더 보낸다 (아직 문제가 남아 있을 때만 메일이 간다)
        rs = resend.lower()
        n0 = len(alerts)
        alerts = {k: v for k, v in alerts.items() if not (v.get("site") == rs or rs in str(v.get("url", "")).lower())}
        logger.info("🔁 재발송: 알림 기록 %d건을 지우고 다시 확인", n0 - len(alerts))
    stamp = datetime.now().strftime("%y%m%d_%H%M")
    run_at = datetime.now().strftime("%Y-%m-%d %H:%M")
    logger.info("🔎 대상 %d개 페이지 (%s)", len(targets), ", ".join(sorted({s for s, _ in targets})))

    def worker(chunk: list[tuple[str, str]]) -> list[dict]:
        out = []
        with sync_playwright() as p:
            kw = {"headless": BROWSER_HEADLESS}
            if BROWSER_CHANNEL:
                kw["channel"] = BROWSER_CHANNEL
            browser = p.chromium.launch(**kw)
            try:
                for site, url in chunk:
                    re_base = bool(rebaseline) and (rebaseline.lower() == site or rebaseline.lower() in url.lower())
                    base = None if re_base else baseline.get(url, {}).get("components")
                    r = check_one(browser, site, url, base, stamp)
                    r["rebaselined"] = re_base
                    out.append(r)
                    logger.info("%s %s %s: 컴포넌트 %d개%s", "⚠️" if r["issues"] else "✅", site, url,
                                len(r["now"] or []), " · " + "; ".join(f"{i['kind']} {i['type']}" for i in r["issues"]) if r["issues"] else "")
            finally:
                browser.close()
        return out

    chunks = [targets[i::MAX_WORKERS] for i in range(MAX_WORKERS)]
    results: list[dict] = []
    with ThreadPoolExecutor(max_workers=MAX_WORKERS) as ex:
        for part in ex.map(worker, [c for c in chunks if c]):
            results.extend(part)

    new, still, hist = [], [], []
    open_keys: dict[str, dict] = {}
    for r in results:
        url = r["url"]
        if r["now"]:
            prev = baseline.get(url)
            if prev is None or r["rebaselined"]:
                baseline[url] = {"site": r["site"], "since": run_at, "components": r["now"]}
                logger.info("📌 기준 저장: %s %s (%d개)", r["site"], url, len(r["now"]))
            else:
                prev["components"] = merge_baseline(prev["components"], r["now"])
                prev["checked"] = run_at
        for it in r["issues"]:
            k = issue_key(url, it)
            row = {"site": r["site"], "url": url, **it, "page_shot": str(r["shot"]) if r["shot"] else ""}
            open_keys[k] = row
            (still if k in alerts else new).append(row)
            hist.append([run_at, r["site"], url, str(len(r["now"] or [])), it["kind"], it["type"], str(it["n"]), it["detail"]])
        if not r["issues"]:
            hist.append([run_at, r["site"], url, str(len(r["now"] or [])), "정상", "", "", ""])
    target_urls = {u for _, u in targets}
    # 기준을 다시 잡은 페이지의 열린 알림은 '복구됨' 으로 알리지 않고 지운다 (의도된 변경으로 받아들인 것)
    rebased = {r["url"] for r in results if r["rebaselined"] and r["now"]}
    alerts = {k: v for k, v in alerts.items() if v.get("url") not in rebased}
    recovered = [v for k, v in alerts.items() if k not in open_keys and v.get("url") in target_urls]

    sent = False
    if mail and MAIL_ON_ISSUE and (new or recovered):
        sent = send_mail(new, still, recovered, "[재발송]" if resend else "")
    if mail and MAIL_ON_ISSUE:
        # 보낸 직후에는 도착을 기다려 옮기고, 보낸 게 없어도 지난 실행에서 못 옮긴 메일이 있으면 옮긴다
        move_alert_mails(MAIL_MOVE_WAIT_SEC if sent else 0)
    if sent or not mail or not MAIL_ON_ISSUE:
        # 보낸 것만 '알림 완료' 로 남긴다. 메일이 실패하면 다음 실행 때 다시 보낸다
        alerts = {k: v for k, v in alerts.items() if k in open_keys or v.get("url") not in target_urls}
        for row in new:
            alerts[issue_key(row["url"], row)] = {**row, "first_seen": run_at}
    _save_json(BASELINE_JSON, baseline)
    _prune_baseline_shots(baseline)
    _save_json(ALERT_STATE_JSON, alerts)
    _append_history(hist)
    logger.info("✅ 완료: 페이지 %d · 새 문제 %d · 계속 %d · 복구 %d%s", len(results), len(new), len(still),
                len(recovered), " · 메일 보냄" if sent else "")
    return 0


def _setup_logging() -> None:
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    handlers: list[logging.Handler] = [logging.FileHandler(OUTPUT_DIR / RUN_LOG, mode="w", encoding="utf-8")]
    if sys.stderr is not None:
        try:
            sys.stderr.reconfigure(encoding="utf-8", errors="replace")
        except Exception:
            pass
        handlers.append(logging.StreamHandler())
    logging.basicConfig(level=logging.INFO, format="[%(asctime)s] %(message)s", datefmt="%Y-%m-%d %H:%M:%S",
                        handlers=handlers)


def main() -> None:
    ap = argparse.ArgumentParser(description="캠페인 페이지 컴포넌트가 사라지거나 비면 알린다.")
    ap.add_argument("--sites", help="쉼표 구분 site (예: uk,au). 미지정 시 TARGET_SITES")
    ap.add_argument("--no-mail", action="store_true", help="메일 없이 결과만")
    ap.add_argument("--rebaseline", help="이 site 또는 URL 일부의 기준을 지금 상태로 다시 잡는다")
    ap.add_argument("--resend", help="이 site 또는 URL 일부의 남아 있는 문제를 다시 보낸다 (제목에 [재발송])")
    ap.add_argument("--list", action="store_true", help="대상 URL 만 출력")
    a = ap.parse_args()
    _setup_logging()
    sites = [s.strip().lower() for s in a.sites.split(",")] if a.sites else None
    if a.list:
        for s, u in load_targets(sites):
            print(s, u)
        return
    started = time.monotonic()
    code = run(sites, mail=not a.no_mail, rebaseline=a.rebaseline, resend=a.resend)
    logger.info("⏱️ 총 %d초", round(time.monotonic() - started))
    raise SystemExit(code)


if __name__ == "__main__":
    main()
