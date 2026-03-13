"""
pcn_checker.py
==============
Microchip PCN 페이지에서 PCN 목록을 수집하고,
고객 파트번호 엑셀과 매칭하여 영향받는 고객 목록을 추출합니다.

핵심 변경 사항
--------------
- 오래된 고정 API 호출 대신 Selenium + Chrome DevTools(Network) 기반으로
  브라우저가 실제로 받는 응답(JSON/XHR/Fetch)을 우선 수집합니다.
- GUI/CLI에서는 최근 N일 대신 시작일/종료일 기준으로 조회할 수 있습니다.
- 네트워크 응답 파싱이 실패할 경우 DOM 페이지네이션 폴백을 사용합니다.
"""

from __future__ import annotations

import argparse
import base64
import json
import re
import time
from datetime import date, datetime, timedelta
from pathlib import Path
from typing import Any
from urllib.parse import quote_plus

from html import unescape
from html.parser import HTMLParser
from urllib.error import HTTPError, URLError
from urllib.request import Request, urlopen

from openpyxl import load_workbook


PCN_SUPPORT_URL = "https://www.microchip.com/en-us/support/product-change-notification"
PCN_PAGE_URL = "https://www.microchip.com/product-change-notifications/#/"
PCN_FILTER_URL = "https://www.microchip.com/product-change-notifications/?filter={query}&type={filter_type}"

PART_PATTERN = re.compile(
    r"\b(MIC\w+|MCP\w+|ATSAM\w+|ATSAMC\w+|ATMEGA\w+|ATTINY\w+|PIC\w+|DSPIC\w+|SST\w+|ENC\w+|KSZ\w+|LAN\w+|USB\w+)\b",
    re.IGNORECASE,
)

PCN_ID_PATTERN = re.compile(r"^[A-Z0-9]{2,}(?:[-_/][A-Z0-9]{2,})+$", re.IGNORECASE)

DATE_FORMATS = (
    "%Y-%m-%d",
    "%Y/%m/%d",
    "%Y-%m-%dT%H:%M:%S",
    "%Y-%m-%dT%H:%M:%S.%f",
    "%Y-%m-%dT%H:%M:%SZ",
    "%Y-%m-%d %H:%M:%S",
    "%m/%d/%Y",
    "%m/%d/%y",
    "%b %d, %Y",
    "%B %d, %Y",
    "%d-%b-%Y",
    "%d %b %Y",
)


USER_AGENT = "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/145.0.0.0 Safari/537.36"

KNOWN_PCN_TYPES = {
    "manufacturing change",
    "document change",
    "product discontinuation",
    "end of life",
    "eol",
    "quality / reliability alert",
    "quality/reliability alert",
    "quality and reliability alert",
    "quality alert",
    "reliability alert",
    "notification",
    "withdraw",
}

DOCUMENT_CELL_HINTS = {
    "pdf", "xls", "xlsx", "csv", "download", "view", "attachment", "attachments",
    "affected cpn", "affected cpns", "documents", "link",
}


class _PCNTableHTMLParser(HTMLParser):
    def __init__(self):
        super().__init__()
        self.in_tbody = False
        self.in_tr = False
        self.in_td = False
        self.current_cells: list[str] = []
        self.current_links: list[str] = []
        self.current_chunks: list[str] = []
        self.rows: list[dict] = []

    def handle_starttag(self, tag, attrs):
        attrs_dict = dict(attrs)
        if tag == "tbody":
            self.in_tbody = True
        elif self.in_tbody and tag == "tr":
            self.in_tr = True
            self.current_cells = []
            self.current_links = []
            self.current_chunks = []
        elif self.in_tr and tag == "td":
            self.in_td = True
            self.current_chunks = []
        elif self.in_tr and tag == "a":
            href = normalize_pcn_url(attrs_dict.get("href") or "")
            if href and href not in self.current_links:
                self.current_links.append(href)

    def handle_endtag(self, tag):
        if tag == "tbody":
            self.in_tbody = False
        elif self.in_tr and tag == "td":
            value = unescape(" ".join(self.current_chunks)).replace("\xa0", " ")
            value = re.sub(r"\s+", " ", value).strip()
            self.current_cells.append(value)
            self.current_chunks = []
            self.in_td = False
        elif self.in_tbody and tag == "tr":
            if self.current_cells:
                self.rows.append({"texts": self.current_cells[:], "hrefs": self.current_links[:]})
            self.in_tr = False
            self.in_td = False
            self.current_cells = []
            self.current_links = []
            self.current_chunks = []

    def handle_data(self, data):
        if self.in_td and data:
            self.current_chunks.append(data)


_AFFECTED_DOC_CACHE: dict[tuple[str, str], tuple[bool, list[str]]] = {}


def _normalize_search_token(value: Any) -> str:
    text = str(value or "").upper().strip()
    return re.sub(r"[^A-Z0-9]", "", text)


def _text_has_part_token(text: Any, query: Any) -> bool:
    hay = str(text or "").upper()
    needle = str(query or "").upper().strip()
    if not hay or not needle:
        return False
    if needle in hay:
        return True
    needle_base = str(needle).split("/")[0].split("-")[0].strip()
    if needle_base and needle_base in hay:
        return True
    return _normalize_search_token(needle) in _normalize_search_token(hay)


def _download_text(url: str, timeout: int = 20) -> str:
    req = Request(url, headers={"User-Agent": USER_AGENT})
    with urlopen(req, timeout=timeout) as resp:
        data = resp.read()
    for encoding in ("utf-8-sig", "utf-8", "latin1"):
        try:
            return data.decode(encoding, errors="ignore")
        except Exception:
            continue
    return data.decode("utf-8", errors="ignore")


def _inspect_affected_doc_for_part(url: str, query: str) -> tuple[bool, list[str]]:
    cache_key = (str(url or ""), _normalize_search_token(query))
    if cache_key in _AFFECTED_DOC_CACHE:
        return _AFFECTED_DOC_CACHE[cache_key]

    try:
        text = _download_text(url)
    except (HTTPError, URLError, TimeoutError, ValueError, OSError):
        result = (False, [])
        _AFFECTED_DOC_CACHE[cache_key] = result
        return result

    lines: list[str] = []
    for raw_line in str(text).splitlines():
        line = raw_line.strip()
        if not line:
            continue
        if _text_has_part_token(line, query):
            lines.append(line[:300])
        if len(lines) >= 5:
            break

    result = (bool(lines), lines)
    _AFFECTED_DOC_CACHE[cache_key] = result
    return result


def _find_primary_search_input(driver):
    script = r"""
const visible = (el) => {
  if (!el) return false;
  const s = window.getComputedStyle(el);
  const r = el.getBoundingClientRect();
  return s.display !== 'none' && s.visibility !== 'hidden' && r.width > 120 && r.height > 20;
};
const inputs = Array.from(document.querySelectorAll('input[type="text"], input:not([type])'));
for (const el of inputs) {
  const inputMode = (el.getAttribute('inputmode') || '').toLowerCase();
  if (inputMode === 'none') continue;
  if (!visible(el)) continue;
  return el;
}
return null;
"""
    try:
        return driver.execute_script(script)
    except Exception:
        return None


def _set_site_search_query(driver, query: str) -> bool:
    element = _find_primary_search_input(driver)
    if not element:
        return False
    try:
        driver.execute_script(
            r"""
const el = arguments[0];
const value = arguments[1];
el.focus();
el.value = '';
el.dispatchEvent(new Event('input', { bubbles: true }));
el.value = value;
el.dispatchEvent(new Event('input', { bubbles: true }));
el.dispatchEvent(new Event('change', { bubbles: true }));
el.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', code: 'Enter', bubbles: true }));
el.dispatchEvent(new KeyboardEvent('keyup', { key: 'Enter', code: 'Enter', bubbles: true }));
""",
            element,
            query,
        )
        return True
    except Exception:
        return False


def _get_site_search_query(driver) -> str:
    element = _find_primary_search_input(driver)
    if not element:
        return ""
    try:
        value = driver.execute_script(
            "return (arguments[0].value || arguments[0].getAttribute('value') || '').toString();",
            element,
        )
        return str(value or "").strip()
    except Exception:
        return ""


def _ensure_site_search_query(driver, query: str, attempts: int = 3, settle_seconds: float = 2.0) -> bool:
    expected = str(query or "").strip().upper()
    if not expected:
        return False

    for _ in range(max(1, attempts)):
        current = _get_site_search_query(driver).strip().upper()
        if current == expected:
            return True
        if not _set_site_search_query(driver, query):
            time.sleep(settle_seconds)
            continue
        time.sleep(settle_seconds)
        current = _get_site_search_query(driver).strip().upper()
        if current == expected:
            return True
    return False


def _collect_current_page_pcns(driver) -> list[dict]:
    try:
        return _collect_visible_rows(driver)
    except Exception:
        return []


def _enrich_part_match_info(
    item: dict,
    query: str,
    inspect_docs: bool = True,
    assume_site_search_match: bool = False,
) -> dict | None:
    candidate = dict(item)
    reasons: list[str] = []
    query_text = str(query or "").strip().upper()

    if assume_site_search_match:
        reasons.append("site-search")

    combined = " ".join(
        [
            str(candidate.get("pcn_number") or ""),
            str(candidate.get("description") or ""),
            str(candidate.get("pcn_type") or ""),
            " ".join(candidate.get("affected_parts") or []),
        ]
    )
    if _text_has_part_token(combined, query_text):
        reasons.append("row-text")

    affected_csv_url = str(candidate.get("affected_cpn_csv_url") or "")
    matching_lines: list[str] = []
    if inspect_docs and affected_csv_url:
        matched, lines = _inspect_affected_doc_for_part(affected_csv_url, query_text)
        if matched:
            reasons.append("affected-csv")
            matching_lines = lines
            affected_parts = [str(x).upper() for x in candidate.get("affected_parts") or [] if str(x).strip()]
            if query_text and query_text not in affected_parts:
                affected_parts.append(query_text)
            candidate["affected_parts"] = affected_parts

    if not reasons:
        return None

    candidate["matched_query"] = query_text
    candidate["match_reason"] = ", ".join(dict.fromkeys(reasons))
    candidate["matching_lines"] = matching_lines
    return candidate


NETWORK_HOOK_JS = r"""
(() => {
  if (window.__pcnHookInstalled) {
    return;
  }
  window.__pcnHookInstalled = true;
  window.__pcnNetworkLog = window.__pcnNetworkLog || [];

  const pushRecord = (record) => {
    try {
      const body = String(record.body || "");
      window.__pcnNetworkLog.push({
        url: String(record.url || ""),
        type: String(record.type || ""),
        status: Number(record.status || 0),
        contentType: String(record.contentType || ""),
        body: body.length > 1500000 ? body.slice(0, 1500000) : body,
        ts: Date.now(),
      });
      if (window.__pcnNetworkLog.length > 250) {
        window.__pcnNetworkLog.splice(0, window.__pcnNetworkLog.length - 250);
      }
    } catch (e) {
      // ignore
    }
  };

  const originalFetch = window.fetch;
  if (originalFetch) {
    window.fetch = async function (...args) {
      const response = await originalFetch.apply(this, args);
      try {
        const clone = response.clone();
        const body = await clone.text();
        pushRecord({
          type: 'fetch',
          url: response.url || (args[0] && String(args[0])) || '',
          status: response.status,
          contentType: response.headers.get('content-type') || '',
          body,
        });
      } catch (e) {
        // ignore
      }
      return response;
    };
  }

  const originalOpen = XMLHttpRequest.prototype.open;
  const originalSend = XMLHttpRequest.prototype.send;
  XMLHttpRequest.prototype.open = function (method, url, ...rest) {
    this.__pcnUrl = String(url || '');
    return originalOpen.call(this, method, url, ...rest);
  };
  XMLHttpRequest.prototype.send = function (...args) {
    this.addEventListener('loadend', function () {
      try {
        pushRecord({
          type: 'xhr',
          url: this.responseURL || this.__pcnUrl || '',
          status: this.status,
          contentType: this.getResponseHeader('content-type') || '',
          body: typeof this.responseText === 'string' ? this.responseText : '',
        });
      } catch (e) {
        // ignore
      }
    });
    return originalSend.apply(this, args);
  };
})();
"""

DEEP_QUERY_JS = r"""
const selector = arguments[0];
const out = [];
const seen = new Set();
function collect(root) {
  if (!root || !root.querySelectorAll) return;
  let matches = [];
  try { matches = Array.from(root.querySelectorAll(selector)); } catch (e) { matches = []; }
  for (const el of matches) {
    if (!seen.has(el)) {
      seen.add(el);
      out.push(el);
    }
  }
  let all = [];
  try { all = Array.from(root.querySelectorAll('*')); } catch (e) { all = []; }
  for (const el of all) {
    if (el.shadowRoot) collect(el.shadowRoot);
    if (el.tagName === 'IFRAME') {
      try {
        if (el.contentDocument) collect(el.contentDocument);
      } catch (e) {}
    }
  }
}
collect(document);
return out;
"""

DEEP_TEXT_CLICK_JS = r"""
const targets = (arguments[0] || []).map(x => String(x || '').trim().toLowerCase()).filter(Boolean);
function isVisible(el) {
  if (!el) return false;
  const style = window.getComputedStyle(el);
  if (!style) return false;
  return style.display !== 'none' && style.visibility !== 'hidden' && el.offsetParent !== null;
}
function findIn(root) {
  if (!root || !root.querySelectorAll) return null;
  let elems = [];
  try { elems = Array.from(root.querySelectorAll('a,button,[role="button"],input[type="button"],input[type="submit"]')); } catch (e) { elems = []; }
  for (const el of elems) {
    const text = (el.innerText || el.textContent || el.value || '').replace(/\s+/g, ' ').trim().toLowerCase();
    if (!text || !isVisible(el)) continue;
    if (targets.some(t => text.includes(t))) return el;
  }
  let all = [];
  try { all = Array.from(root.querySelectorAll('*')); } catch (e) { all = []; }
  for (const el of all) {
    if (el.shadowRoot) {
      const found = findIn(el.shadowRoot);
      if (found) return found;
    }
    if (el.tagName === 'IFRAME') {
      try {
        if (el.contentDocument) {
          const found = findIn(el.contentDocument);
          if (found) return found;
        }
      } catch (e) {}
    }
  }
  return null;
}
const found = findIn(document);
if (found) {
  found.click();
  return true;
}
return false;
"""

EXTRACT_ROWS_DEEP_JS = r"""
function collectRoots(root, roots) {
  if (!root || !root.querySelectorAll) return;
  roots.push(root);
  let all = [];
  try { all = Array.from(root.querySelectorAll('*')); } catch (e) { all = []; }
  for (const el of all) {
    if (el.shadowRoot) collectRoots(el.shadowRoot, roots);
    if (el.tagName === 'IFRAME') {
      try {
        if (el.contentDocument) collectRoots(el.contentDocument, roots);
      } catch (e) {}
    }
  }
}
function visible(el) {
  if (!el) return false;
  const s = window.getComputedStyle(el);
  if (!s) return false;
  return s.display !== 'none' && s.visibility !== 'hidden';
}
const roots = [];
collectRoots(document, roots);
const rows = [];
const seen = new Set();
for (const root of roots) {
  let candidates = [];
  try { candidates = Array.from(root.querySelectorAll('tbody tr, table tr, [role="row"]')); } catch (e) { candidates = []; }
  for (const row of candidates) {
    if (!visible(row)) continue;
    const key = row.innerText || row.textContent || '';
    if (!key.trim() || seen.has(key)) continue;
    seen.add(key);
    let cells = [];
    try { cells = Array.from(row.querySelectorAll('td,th,[role="gridcell"],[role="columnheader"]')); } catch (e) { cells = []; }
    const texts = (cells.length ? cells : [row]).map(el => (el.innerText || el.textContent || '').replace(/\s+/g, ' ').trim()).filter(Boolean);
    if (texts.length < 2) continue;
    const hrefs = Array.from(row.querySelectorAll('a[href]')).map(a => a.href).filter(Boolean);
    rows.push({texts, hrefs});
  }
}
return rows;
"""


EXTRACT_GENERIC_CARDS_DEEP_JS = r"""
function collectRoots(root, roots) {
  if (!root || !root.querySelectorAll) return;
  roots.push(root);
  let all = [];
  try { all = Array.from(root.querySelectorAll('*')); } catch (e) { all = []; }
  for (const el of all) {
    if (el.shadowRoot) collectRoots(el.shadowRoot, roots);
    if (el.tagName === 'IFRAME') {
      try {
        if (el.contentDocument) collectRoots(el.contentDocument, roots);
      } catch (e) {}
    }
  }
}
function visible(el) {
  if (!el) return false;
  const s = window.getComputedStyle(el);
  if (!s) return false;
  const rect = el.getBoundingClientRect();
  return s.display !== 'none' && s.visibility !== 'hidden' && rect.width > 40 && rect.height > 20;
}
function normalize(text) {
  return String(text || '').replace(/\u00a0/g, ' ').replace(/\s+/g, ' ').trim();
}
const dateRe = /\b(?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[a-z]*\s+\d{1,2},\s+\d{4}\b|\b\d{4}[\/-]\d{1,2}[\/-]\d{1,2}\b|\b\d{1,2}[\/-]\d{1,2}[\/-]\d{2,4}\b/i;
const pcnRe = /\b[A-Z0-9]{2,}(?:[-_/][A-Z0-9]{2,})+\b/;
const roots = [];
collectRoots(document, roots);
const out = [];
const seen = new Set();
for (const root of roots) {
  let candidates = [];
  try {
    candidates = Array.from(root.querySelectorAll('div, li, article, section, tr'));
  } catch (e) {
    candidates = [];
  }
  for (const el of candidates) {
    if (!visible(el)) continue;
    let text = '';
    try { text = normalize(el.innerText || el.textContent || ''); } catch (e) { text = ''; }
    if (!text || text.length < 25 || text.length > 800) continue;
    if (!dateRe.test(text) || !pcnRe.test(text)) continue;
    const links = Array.from(el.querySelectorAll('a[href]')).map(a => a.href).filter(Boolean);
    const lines = String(el.innerText || el.textContent || '').split(/\n+/).map(normalize).filter(Boolean);
    const texts = [];
    for (const line of lines) {
      if (!texts.includes(line)) texts.push(line);
    }
    const signature = texts.join(' | ');
    if (!signature || seen.has(signature)) continue;
    seen.add(signature);
    out.push({texts, hrefs: links.slice(0, 5)});
  }
}
return out;
"""

FIND_NEXT_BUTTON_DEEP_JS = r"""
function collectRoots(root, roots) {
  if (!root || !root.querySelectorAll) return;
  roots.push(root);
  let all = [];
  try { all = Array.from(root.querySelectorAll('*')); } catch (e) { all = []; }
  for (const el of all) {
    if (el.shadowRoot) collectRoots(el.shadowRoot, roots);
    if (el.tagName === 'IFRAME') {
      try {
        if (el.contentDocument) collectRoots(el.contentDocument, roots);
      } catch (e) {}
    }
  }
}
function isVisible(el) {
  if (!el) return false;
  const s = window.getComputedStyle(el);
  if (!s) return false;
  return s.display !== 'none' && s.visibility !== 'hidden' && !el.disabled;
}
const roots = [];
collectRoots(document, roots);
const candidates = [];
for (const root of roots) {
  let elems = [];
  try { elems = Array.from(root.querySelectorAll('button,a,[role="button"]')); } catch (e) { elems = []; }
  for (const el of elems) {
    const text = (el.innerText || el.textContent || el.getAttribute('aria-label') || el.getAttribute('title') || '').replace(/\s+/g, ' ').trim().toLowerCase();
    const cls = (el.className || '').toString().toLowerCase();
    const ariaDisabled = (el.getAttribute('aria-disabled') || '').toLowerCase();
    if (!isVisible(el)) continue;
    if (ariaDisabled === 'true' || cls.includes('disabled')) continue;
    if (text.includes('next') || text === '>' || text.includes('›') || text.includes('→') || text.includes('go to next page')) {
      candidates.push(el);
    }
  }
}
return candidates.length ? candidates[0] : null;
"""


# ──────────────────────────────────────────────────────────────────────────────
# 날짜 / 값 정규화
# ──────────────────────────────────────────────────────────────────────────────

def parse_any_date(value: Any) -> date | None:
    if value is None:
        return None

    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value

    if isinstance(value, (int, float)):
        try:
            # epoch seconds / milliseconds 둘 다 흡수
            ts = float(value)
            if ts > 10_000_000_000:
                ts = ts / 1000.0
            return datetime.fromtimestamp(ts).date()
        except Exception:
            return None

    text = str(value).strip()
    if not text:
        return None

    # ISO 문자열은 앞 10자리만 써도 충분한 경우가 많음
    iso_candidate = text[:10]
    try:
        return datetime.strptime(iso_candidate, "%Y-%m-%d").date()
    except Exception:
        pass

    for fmt in DATE_FORMATS:
        try:
            return datetime.strptime(text, fmt).date()
        except Exception:
            continue

    # Jan 2 2026 같은 형태 보정
    simplified = re.sub(r"\s+", " ", text.replace(".", " ")).strip()
    for fmt in ("%b %d %Y", "%B %d %Y"):
        try:
            return datetime.strptime(simplified, fmt).date()
        except Exception:
            continue

    return None



def parse_date_input(value: Any) -> date | None:
    return parse_any_date(value)



def resolve_date_range(
    start_date: Any = None,
    end_date: Any = None,
    days_back: int | None = 7,
) -> tuple[date, date]:
    end_dt = parse_date_input(end_date) or date.today()
    start_dt = parse_date_input(start_date)

    if start_dt is None:
        days = int(days_back or 7)
        start_dt = end_dt - timedelta(days=days)

    if start_dt > end_dt:
        raise ValueError("시작일이 종료일보다 늦을 수 없습니다.")

    return start_dt, end_dt



def normalize_pcn_url(url: str) -> str:
    url = str(url or "").strip()
    if not url:
        return ""

    if url.startswith(("http://", "https://")):
        return url
    if url.startswith("#/"):
        return "https://www.microchip.com/product-change-notifications/" + url
    if url.startswith("/"):
        return "https://www.microchip.com" + url
    return url



def build_pcn_search_url(pcn_number: str) -> str:
    number = str(pcn_number or "").strip()
    if not number:
        return ""
    return PCN_FILTER_URL.format(query=quote_plus(number), filter_type="notifidocnumber")



def _first_value(mapping: dict, keys: list[str]) -> Any:
    for key in keys:
        if key in mapping and mapping.get(key) not in (None, "", []):
            return mapping.get(key)
    return None



def _normalize_affected_parts(value: Any) -> list[str]:
    if value is None:
        return []

    if isinstance(value, str):
        items = re.split(r"[,;\n\r\t]+", value)
    elif isinstance(value, (list, tuple, set)):
        items = []
        for item in value:
            if isinstance(item, dict):
                nested = _first_value(
                    item,
                    [
                        "cpn",
                        "CPN",
                        "part",
                        "partNumber",
                        "catalogPartNumber",
                        "name",
                        "value",
                    ],
                )
                if nested:
                    items.append(str(nested))
            else:
                items.append(str(item))
    else:
        items = [str(value)]

    normalized: list[str] = []
    seen: set[str] = set()
    for item in items:
        part = str(item or "").strip().upper()
        if not part or part in seen:
            continue
        seen.add(part)
        normalized.append(part)
    return normalized



def _looks_like_pcn_number(value: str) -> bool:
    text = str(value or "").strip()
    if not text or len(text) < 6:
        return False
    if PCN_ID_PATTERN.match(text):
        return True
    # CCB 7520 같은 제목 prefix가 들어오는 경우도 허용
    return bool(re.search(r"[A-Z]{2,}\s*\d{3,}", text, re.IGNORECASE))



def _normalize_candidate_record(item: dict, source_url: str = "") -> dict | None:
    if not isinstance(item, dict):
        return None

    pcn_number = _first_value(
        item,
        [
            "pcnNumber",
            "notificationId",
            "notificationID",
            "notificationTrackingNumber",
            "trackingNumber",
            "documentNumber",
            "docNumber",
            "number",
            "id",
        ],
    )
    description = _first_value(
        item,
        [
            "description",
            "title",
            "subject",
            "notificationSubject",
            "notificationDescription",
            "summary",
            "text",
        ],
    )
    raw_date = _first_value(
        item,
        [
            "publishedDate",
            "publishDate",
            "date",
            "notificationDate",
            "createdDate",
            "updatedDate",
            "postDate",
            "releaseDate",
        ],
    )
    pcn_type = _first_value(
        item,
        ["pcnType", "type", "notificationType", "status", "category"],
    )
    pcn_url = _first_value(
        item,
        [
            "pcnUrl",
            "pcnURL",
            "detailUrl",
            "detailURL",
            "notificationUrl",
            "notificationURL",
            "url",
            "link",
            "href",
        ],
    )
    affected_parts = _first_value(
        item,
        [
            "affectedParts",
            "affectedCpns",
            "affectedCPNs",
            "parts",
            "cpns",
            "catalogPartNumbers",
        ],
    )

    date_obj = parse_any_date(raw_date)
    pcn_number_text = str(pcn_number or "").strip()
    description_text = str(description or "").strip()

    # 일부 응답은 id가 숫자이고 description/title에 실제 번호가 포함될 수 있음
    if (not _looks_like_pcn_number(pcn_number_text)) and description_text:
        match = re.search(r"\b([A-Z0-9]{2,}(?:[-_/][A-Z0-9]{2,})+)\b", description_text, re.IGNORECASE)
        if match:
            pcn_number_text = match.group(1)

    if not date_obj:
        return None
    if not (pcn_number_text or description_text):
        return None
    if not _looks_like_pcn_number(pcn_number_text):
        return None

    normalized_url = normalize_pcn_url(str(pcn_url or "").strip())
    if not normalized_url:
        normalized_url = build_pcn_search_url(pcn_number_text)

    return {
        "pcn_number": pcn_number_text,
        "date": date_obj.strftime("%Y-%m-%d"),
        "description": description_text,
        "pcn_type": str(pcn_type or "").strip(),
        "affected_parts": _normalize_affected_parts(affected_parts),
        "pcn_url": normalized_url,
        "source_url": source_url,
    }



def _extract_pcn_records_from_payload(payload: Any, source_url: str = "") -> list[dict]:
    candidates: list[list[dict]] = []

    def walk(node: Any):
        if isinstance(node, list):
            if node and all(isinstance(x, dict) for x in node):
                normalized = [
                    _normalize_candidate_record(item, source_url=source_url)
                    for item in node
                ]
                valid = [item for item in normalized if item]
                if valid and len(valid) >= max(2, len(node) // 4):
                    candidates.append(valid)
            for item in node:
                walk(item)
        elif isinstance(node, dict):
            for value in node.values():
                walk(value)

    walk(payload)

    if not candidates:
        return []

    # 가장 많은 정상 레코드를 가진 목록을 우선 사용
    best = max(candidates, key=len)

    deduped: list[dict] = []
    seen: set[tuple[str, str]] = set()
    for item in best:
        key = (item["pcn_number"], item["date"])
        if key in seen:
            continue
        seen.add(key)
        deduped.append(item)
    return deduped



def _install_network_capture_hooks(driver) -> None:
    try:
        driver.execute_cdp_cmd(
            "Page.addScriptToEvaluateOnNewDocument",
            {"source": NETWORK_HOOK_JS},
        )
    except Exception:
        pass
    try:
        driver.execute_script(NETWORK_HOOK_JS)
    except Exception:
        pass



def _deep_query(driver, selector: str):
    try:
        return driver.execute_script(DEEP_QUERY_JS, selector) or []
    except Exception:
        return []



def _deep_click_by_text(driver, texts: list[str]) -> bool:
    try:
        return bool(driver.execute_script(DEEP_TEXT_CLICK_JS, texts))
    except Exception:
        return False



def _dismiss_common_popups(driver) -> None:
    candidates = [
        ["accept", "agree", "allow all", "continue", "got it", "ok"],
        ["close", "dismiss", "cancel"],
    ]
    for group in candidates:
        try:
            if _deep_click_by_text(driver, group):
                time.sleep(1)
        except Exception:
            continue



def _extract_json_bodies_from_js_hook(driver) -> list[tuple[str, Any]]:
    payloads: list[tuple[str, Any]] = []
    try:
        logs = driver.execute_script("return window.__pcnNetworkLog || [];") or []
    except Exception:
        return payloads

    for item in logs:
        if not isinstance(item, dict):
            continue
        body = str(item.get("body") or "").strip()
        url = str(item.get("url") or "")
        content_type = str(item.get("contentType") or "")
        if not body:
            continue
        if not (
            "json" in content_type.lower()
            or body.startswith("{")
            or body.startswith("[")
            or any(token in url.lower() for token in ("pcn", "notification", "change"))
        ):
            continue
        parsed: Any | None = None
        if body.startswith("{") or body.startswith("["):
            try:
                parsed = json.loads(body)
            except Exception:
                parsed = None
        if parsed is None:
            continue
        payloads.append((url, parsed))
    return payloads



def _save_debug_state(driver, prefix: str = "pcn_debug") -> None:
    try:
        driver.save_screenshot(f"{prefix}.png")
    except Exception:
        pass
    try:
        Path(f"{prefix}.html").write_text(driver.page_source, encoding="utf-8")
    except Exception:
        pass
    try:
        meta = {
            "url": driver.current_url,
            "title": driver.title,
        }
        Path(f"{prefix}.json").write_text(json.dumps(meta, ensure_ascii=False, indent=2), encoding="utf-8")
    except Exception:
        pass


# ──────────────────────────────────────────────────────────────────────────────
# Selenium 기반 네트워크 수집
# ──────────────────────────────────────────────────────────────────────────────

def _build_driver(headless: bool = False):
    try:
        from selenium import webdriver
        from selenium.webdriver.chrome.options import Options
        from selenium.webdriver.chrome.service import Service
        from webdriver_manager.chrome import ChromeDriverManager
    except ImportError as exc:
        raise RuntimeError(
            "selenium 또는 webdriver-manager가 설치되지 않았습니다. "
            "pip install selenium webdriver-manager"
        ) from exc

    options = Options()
    if headless:
        options.add_argument("--headless=new")
    options.add_argument("--no-sandbox")
    options.add_argument("--disable-dev-shm-usage")
    options.add_argument("--window-size=1600,1200")
    options.add_argument("--disable-blink-features=AutomationControlled")
    options.add_argument(
        "user-agent=Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/122.0.0.0 Safari/537.36"
    )
    options.set_capability("goog:loggingPrefs", {"performance": "ALL", "browser": "ALL"})

    driver = webdriver.Chrome(
        service=Service(ChromeDriverManager().install()),
        options=options,
    )
    driver.execute_cdp_cmd("Network.enable", {})
    _install_network_capture_hooks(driver)
    return driver



def _drain_performance_events(driver) -> list[dict]:
    events: list[dict] = []
    try:
        raw_logs = driver.get_log("performance")
    except Exception:
        return events

    for entry in raw_logs:
        try:
            message = json.loads(entry["message"])["message"]
            events.append(message)
        except Exception:
            continue
    return events



def _extract_json_bodies_from_events(driver, events: list[dict], seen_request_ids: set[str]) -> list[tuple[str, Any]]:
    payloads: list[tuple[str, Any]] = []

    for event in events:
        if event.get("method") != "Network.responseReceived":
            continue

        params = event.get("params", {})
        response = params.get("response", {})
        request_id = params.get("requestId")
        resource_type = params.get("type", "")
        url = str(response.get("url") or "")
        mime = str(response.get("mimeType") or "")

        if not request_id or request_id in seen_request_ids:
            continue
        seen_request_ids.add(request_id)

        relevant_url = any(token in url.lower() for token in ("pcn", "notification", "change"))
        relevant_mime = "json" in mime.lower() or resource_type in ("XHR", "Fetch")
        if not (relevant_url or relevant_mime):
            continue

        try:
            body_info = driver.execute_cdp_cmd("Network.getResponseBody", {"requestId": request_id})
        except Exception:
            continue

        body = body_info.get("body", "")
        if body_info.get("base64Encoded"):
            try:
                body = base64.b64decode(body).decode("utf-8", errors="ignore")
            except Exception:
                continue

        if not body:
            continue

        parsed: Any | None = None
        if isinstance(body, str):
            stripped = body.strip()
            if not stripped:
                continue
            if stripped.startswith("{") or stripped.startswith("["):
                try:
                    parsed = json.loads(stripped)
                except Exception:
                    parsed = None
        if parsed is None:
            continue

        payloads.append((url, parsed))

    return payloads



def _wait_for_notifications_ui(driver, timeout: int = 45) -> None:
    from selenium.webdriver.support.ui import WebDriverWait

    wait = WebDriverWait(driver, timeout)
    wait.until(lambda d: d.execute_script("return document.readyState") == "complete")
    _dismiss_common_popups(driver)

    def has_real_ui(d):
        search_inputs = _deep_query(d, "input[type='search'], input[placeholder*='search' i], input[aria-label*='search' i]")
        grids = _deep_query(d, "tbody tr, [role='row'], [role='grid'], table")
        body_text = (d.execute_script("return document.body ? document.body.innerText : ''; ") or "").lower()
        return bool(search_inputs or grids) and "pcn-ui-vue3 doesn't work properly without javascript enabled" not in body_text

    try:
        wait.until(has_real_ui)
        return
    except Exception:
        pass

    # support 랜딩 페이지에 떨어진 경우 View Notifications 강제 클릭
    _deep_click_by_text(driver, ["view notifications", "notifications"])
    time.sleep(3)
    _dismiss_common_popups(driver)

    try:
        wait.until(has_real_ui)
        return
    except Exception:
        pass

    # direct hash route 재시도
    driver.get(PCN_PAGE_URL)
    wait.until(lambda d: d.execute_script("return document.readyState") == "complete")
    _dismiss_common_popups(driver)
    wait.until(has_real_ui)


def _find_next_button(driver):
    from selenium.webdriver.common.by import By

    try:
        deep = driver.execute_script(FIND_NEXT_BUTTON_DEEP_JS)
        if deep:
            return deep
    except Exception:
        pass

    selectors = [
        "li.v-pagination__next button",
        "button[aria-label*='next' i]",
        "button[title*='next' i]",
        "a[aria-label*='next' i]",
        "button[aria-label*='Go to next page' i]",
        "[data-testid*='next' i]",
    ]

    for selector in selectors:
        try:
            elements = driver.find_elements(By.CSS_SELECTOR, selector)
        except Exception:
            elements = []
        for elem in elements:
            try:
                cls = (elem.get_attribute("class") or "").lower()
                aria_disabled = (elem.get_attribute("aria-disabled") or "").lower()
                disabled = elem.get_attribute("disabled")
                if disabled or aria_disabled == "true" or "disabled" in cls:
                    continue
                if elem.is_displayed():
                    return elem
            except Exception:
                continue
    return None


def _harvest_network_pcns(driver, seen_request_ids: set[str]) -> list[dict]:
    records: list[dict] = []
    seen_urls: set[str] = set()

    events = _drain_performance_events(driver)
    payloads = _extract_json_bodies_from_events(driver, events, seen_request_ids)
    payloads.extend(_extract_json_bodies_from_js_hook(driver))

    for url, payload in payloads:
        sig = f"{url}|{type(payload).__name__}"
        if sig in seen_urls:
            continue
        seen_urls.add(sig)
        items = _extract_pcn_records_from_payload(payload, source_url=url)
        if items:
            records.extend(items)
    return records


def _looks_like_document_cell(text: Any) -> bool:
    low = str(text or "").strip().lower()
    if not low:
        return False
    if low in DOCUMENT_CELL_HINTS:
        return True
    if low.startswith("http://") or low.startswith("https://"):
        return True
    if low.endswith((".pdf", ".xls", ".xlsx", ".csv")):
        return True
    if low.startswith("download ") or low.startswith("view "):
        return True
    if "affected cpn" in low:
        return True
    return False


def _looks_like_pcn_type(text: Any) -> bool:
    low = str(text or "").strip().lower()
    if not low:
        return False
    if _looks_like_document_cell(low):
        return False
    if low in KNOWN_PCN_TYPES:
        return True
    if len(low) > 120:
        return False
    return any(
        token in low
        for token in (
            "change",
            "eol",
            "notification",
            "withdraw",
            "document",
            "alert",
            "reliability",
            "quality",
            "discontinuation",
            "life",
            "assembly",
            "site",
            "package",
            "label",
            "material",
            "test",
            "fab",
            "qualification",
        )
    )


def _extract_pcn_type_from_texts(texts: list[str]) -> str:
    tail = [str(x or "").strip() for x in texts[3:]] if len(texts) >= 4 else []
    for text in tail:
        if not text:
            continue
        if parse_any_date(text):
            continue
        if _looks_like_pcn_number(text):
            continue
        if _looks_like_document_cell(text):
            continue
        if len(text) > 90 and not _looks_like_pcn_type(text):
            continue
        return text

    for text in texts:
        text = str(text or "").strip()
        if not text or parse_any_date(text) or _looks_like_pcn_number(text) or _looks_like_document_cell(text):
            continue
        if _looks_like_pcn_type(text):
            return text
    return ""


def _row_to_pcn_item(row: dict, source_url: str = "dom-fallback") -> dict | None:
    texts = [str(x).strip() for x in row.get("texts", []) if str(x).strip()]
    hrefs = [normalize_pcn_url(x) for x in row.get("hrefs", []) if normalize_pcn_url(x)]
    if len(texts) < 2:
        return None

    row_date = None
    pcn_number = ""
    description = ""
    pcn_type = ""

    # Microchip 테이블은 보통 [날짜, PCN번호, 설명, 유형, 문서...] 순서입니다.
    # 가능한 경우 열 위치를 우선 사용하고, 구조가 다를 때만 텍스트 추론으로 폴백합니다.
    if len(texts) >= 4:
        parsed = parse_any_date(texts[0])
        if parsed:
            row_date = parsed
        if _looks_like_pcn_number(texts[1]):
            pcn_number = texts[1]
        if len(texts[2]) > 3:
            description = texts[2]
        pcn_type = _extract_pcn_type_from_texts(texts)

    for text in texts:
        if row_date is None:
            parsed = parse_any_date(text)
            if parsed:
                row_date = parsed
                continue
        if not pcn_number and _looks_like_pcn_number(text):
            pcn_number = text
            continue

    for text in texts:
        if not text:
            continue
        if row_date and parse_any_date(text) == row_date:
            continue
        if pcn_number and pcn_number in text and text.strip() == pcn_number:
            continue
        if not pcn_type and _looks_like_pcn_type(text):
            pcn_type = text
            continue
        if not description and len(text) > 12 and not _looks_like_pcn_type(text) and not _looks_like_document_cell(text):
            description = text

    if not row_date or not pcn_number:
        return None

    detail_url = ""
    affected_csv_url = ""
    affected_pdf_url = ""
    doc_links: list[str] = []
    for href in hrefs:
        href_low = href.lower()
        if href not in doc_links:
            doc_links.append(href)
        if not detail_url and "product-change-notifications/#/" in href_low:
            detail_url = href
        if not affected_csv_url and "affectedcpns=xls" in href_low:
            affected_csv_url = href
        if not affected_pdf_url and "affectedcpns=pdf" in href_low:
            affected_pdf_url = href

    if not detail_url:
        detail_url = build_pcn_search_url(pcn_number)

    return {
        "pcn_number": pcn_number,
        "date": row_date.strftime("%Y-%m-%d"),
        "description": description,
        "pcn_type": pcn_type,
        "affected_parts": [],
        "pcn_url": detail_url,
        "detail_url": detail_url,
        "affected_cpn_csv_url": affected_csv_url,
        "affected_cpn_pdf_url": affected_pdf_url,
        "doc_links": doc_links,
        "source_url": source_url,
    }

def _collect_rows_from_page_source(driver) -> list[dict]:
    try:
        html = driver.page_source or ""
    except Exception:
        html = ""
    if not html:
        return []

    parser = _PCNTableHTMLParser()
    try:
        parser.feed(html)
        parser.close()
    except Exception:
        return []

    results: list[dict] = []
    seen: set[tuple[str, str]] = set()
    for row in parser.rows:
        item = _row_to_pcn_item(row, source_url="page-source-table")
        if not item:
            continue
        key = (item["pcn_number"], item["date"])
        if key in seen:
            continue
        seen.add(key)
        results.append(item)
    return results

def _collect_visible_rows(driver) -> list[dict]:
    results: list[dict] = []
    seen: set[tuple[str, str]] = set()

    for item in _collect_rows_from_page_source(driver):
        key = (item["pcn_number"], item["date"])
        if key in seen:
            continue
        seen.add(key)
        results.append(item)

    row_groups = []
    try:
        standard_rows = driver.execute_script(EXTRACT_ROWS_DEEP_JS) or []
    except Exception:
        standard_rows = []
    row_groups.append((standard_rows, "dom-table"))

    try:
        generic_rows = driver.execute_script(EXTRACT_GENERIC_CARDS_DEEP_JS) or []
    except Exception:
        generic_rows = []
    row_groups.append((generic_rows, "dom-card"))

    for rows, source_name in row_groups:
        for row in rows:
            try:
                item = _row_to_pcn_item(row, source_url=source_name)
                if not item:
                    continue
                key = (item["pcn_number"], item["date"])
                if key in seen:
                    continue
                seen.add(key)
                results.append(item)
            except Exception:
                continue

    return results


def _merge_pcns(target: dict[tuple[str, str], dict], items: list[dict], start_dt: date, end_dt: date) -> None:
    for item in items:
        item_date = parse_any_date(item.get("date"))
        if not item_date:
            continue
        if item_date < start_dt or item_date > end_dt:
            continue
        key = (str(item.get("pcn_number") or ""), item_date.strftime("%Y-%m-%d"))
        if not key[0]:
            continue
        existing = target.get(key)
        if not existing:
            target[key] = item
            continue

        # 기존 값보다 더 정보가 풍부하면 보강
        if not existing.get("description") and item.get("description"):
            existing["description"] = item["description"]
        if not existing.get("pcn_type") and item.get("pcn_type"):
            existing["pcn_type"] = item["pcn_type"]
        if not existing.get("pcn_url") and item.get("pcn_url"):
            existing["pcn_url"] = item["pcn_url"]
        if not existing.get("affected_parts") and item.get("affected_parts"):
            existing["affected_parts"] = item["affected_parts"]



def _sort_pcns(items: list[dict]) -> list[dict]:
    return sorted(
        items,
        key=lambda x: (
            parse_any_date(x.get("date")) or date.min,
            str(x.get("pcn_number") or ""),
        ),
        reverse=True,
    )



def _fetch_pcns_via_network_capture(start_dt: date, end_dt: date, headless: bool = False) -> list[dict]:
    driver = _build_driver(headless=headless)
    collected: dict[tuple[str, str], dict] = {}
    seen_request_ids: set[str] = set()

    try:
        driver.get(PCN_PAGE_URL)
        _wait_for_notifications_ui(driver)
        time.sleep(5)
        print(f"[PCN][network] URL={driver.current_url}")
        print(f"[PCN][network] TITLE={driver.title}")

        # 초기 로드 시점 네트워크 응답 수집
        initial_items = _harvest_network_pcns(driver, seen_request_ids)
        _merge_pcns(collected, initial_items, start_dt, end_dt)

        # 무한 스크롤 / lazy load 대응
        stagnant_scrolls = 0
        last_count = len(collected)
        for _ in range(6):
            driver.execute_script("window.scrollTo(0, document.body.scrollHeight);")
            time.sleep(2.5)
            items = _harvest_network_pcns(driver, seen_request_ids)
            _merge_pcns(collected, items, start_dt, end_dt)
            if len(collected) == last_count:
                stagnant_scrolls += 1
            else:
                stagnant_scrolls = 0
            last_count = len(collected)
            if stagnant_scrolls >= 2:
                break

        # 페이지네이션 순회
        stagnant_pages = 0
        visited_page_signatures: set[str] = set()
        for _ in range(80):
            signature = driver.current_url + "|" + str(len(collected))
            visited_page_signatures.add(signature)

            next_btn = _find_next_button(driver)
            if not next_btn:
                break

            before = len(collected)
            try:
                driver.execute_script("arguments[0].click();", next_btn)
            except Exception:
                try:
                    next_btn.click()
                except Exception:
                    break

            time.sleep(3)
            items = _harvest_network_pcns(driver, seen_request_ids)
            if not items:
                # 네트워크 파싱이 빈 경우 DOM도 보강
                items = _collect_visible_rows(driver)
            _merge_pcns(collected, items, start_dt, end_dt)

            if len(collected) == before:
                stagnant_pages += 1
            else:
                stagnant_pages = 0

            if stagnant_pages >= 2:
                break

        if not collected:
            # 완전 실패 시 DOM 폴백이라도 한 번
            dom_items = _collect_visible_rows(driver)
            _merge_pcns(collected, dom_items, start_dt, end_dt)

        if not collected:
            _save_debug_state(driver, "pcn_network_capture_empty")
        return _sort_pcns(list(collected.values()))

    except Exception as exc:
        _save_debug_state(driver, "pcn_network_capture_error")
        print(f"[PCN] 네트워크 응답 수집 실패: {exc}")
        return []
    finally:
        driver.quit()



def _fetch_pcns_via_dom_pagination(start_dt: date, end_dt: date, headless: bool = False) -> list[dict]:
    driver = _build_driver(headless=headless)
    collected: dict[tuple[str, str], dict] = {}

    try:
        driver.get(PCN_PAGE_URL)
        _wait_for_notifications_ui(driver)
        time.sleep(3)
        print(f"[PCN][dom] URL={driver.current_url}")
        print(f"[PCN][dom] TITLE={driver.title}")

        stagnant_pages = 0
        for _ in range(80):
            items = _collect_visible_rows(driver)
            _merge_pcns(collected, items, start_dt, end_dt)

            next_btn = _find_next_button(driver)
            if not next_btn:
                break

            before = len(collected)
            try:
                driver.execute_script("arguments[0].click();", next_btn)
            except Exception:
                try:
                    next_btn.click()
                except Exception:
                    break
            time.sleep(2.5)

            if len(collected) == before:
                stagnant_pages += 1
            else:
                stagnant_pages = 0
            if stagnant_pages >= 2:
                break

        if not collected:
            _save_debug_state(driver, "pcn_dom_fallback_empty")
        return _sort_pcns(list(collected.values()))

    except Exception as exc:
        _save_debug_state(driver, "pcn_dom_fallback_error")
        print(f"[PCN] DOM 폴백 수집 실패: {exc}")
        return []
    finally:
        driver.quit()



def fetch_recent_pcns(
    days_back: int | None = 7,
    headless: bool = False,
    start_date: Any = None,
    end_date: Any = None,
) -> list[dict]:
    """
    Microchip PCN 페이지에서 지정한 날짜 범위 내 PCN을 반환합니다.

    우선순위
    1) Selenium + Chrome DevTools(Network) 응답 수집
    2) DOM 페이지네이션 폴백
    """
    start_dt, end_dt = resolve_date_range(start_date=start_date, end_date=end_date, days_back=days_back)
    print(f"[PCN] 조회 범위: {start_dt:%Y-%m-%d} ~ {end_dt:%Y-%m-%d}")
    print("[PCN] 브라우저가 실제로 받는 알림 응답(JSON/XHR/Fetch) 우선 수집 중...")

    pcns = _fetch_pcns_via_network_capture(start_dt=start_dt, end_dt=end_dt, headless=headless)
    if pcns:
        print(f"[PCN] 네트워크 응답 기준 {len(pcns)}건 수집 완료")
        return pcns

    print("[PCN] 네트워크 응답 파싱 실패 → DOM 폴백 수집 전환")
    pcns = _fetch_pcns_via_dom_pagination(start_dt=start_dt, end_dt=end_dt, headless=headless)
    if pcns:
        print(f"[PCN] DOM 폴백 기준 {len(pcns)}건 수집 완료")
    else:
        print("[PCN] 수집된 PCN이 없습니다.")
    return pcns


def search_pcns_by_part(
    part_query: str,
    headless: bool = False,
    max_pages: int | None = None,
    inspect_docs: bool = True,
) -> list[dict]:
    query = str(part_query or "").strip()
    if not query:
        return []

    driver = _build_driver(headless=headless)
    collected: dict[tuple[str, str], dict] = {}
    visited_page_signatures: set[str] = set()
    page_limit = max(1, int(max_pages)) if max_pages else 1000

    try:
        driver.get(PCN_FILTER_URL.format(query=quote_plus(query), filter_type="cpn"))
        _wait_for_notifications_ui(driver)
        time.sleep(2.5)
        _dismiss_common_popups(driver)

        search_ok = _ensure_site_search_query(driver, query)
        if not search_ok:
            _save_debug_state(driver, "pcn_part_search_not_applied")
            print(f"[PCN][part] 사이트 검색 적용 실패: {query}")
            print("[PCN][part] 전체 PCN 순회로 폴백하지 않고 종료합니다.")
            return []

        for page_index in range(page_limit):
            rows = _collect_current_page_pcns(driver)
            signature = "\n".join(
                " | ".join(str(t or "").strip() for t in row.get("texts") or [])
                for row in rows
            ).strip()
            if signature and signature in visited_page_signatures:
                print(f"[PCN][part] 동일 페이지 재방문 감지 → 종료 (page={page_index + 1})")
                break
            if signature:
                visited_page_signatures.add(signature)

            page_added = 0
            for row in rows:
                matched = _enrich_part_match_info(
                    row,
                    query=query,
                    inspect_docs=inspect_docs,
                    assume_site_search_match=True,
                )
                if not matched:
                    continue
                key = (matched.get("pcn_number", ""), matched.get("date", ""))
                if not key[0] or key in collected:
                    continue
                collected[key] = matched
                page_added += 1

            print(
                f"[PCN][part] page={page_index + 1} rows={len(rows)} "
                f"new_matches={page_added} total_matches={len(collected)}"
            )

            next_btn = _find_next_button(driver)
            if not next_btn:
                break

            try:
                disabled = str(next_btn.get_attribute("aria-disabled") or "").lower() == "true" or (next_btn.get_attribute("disabled") is not None)
            except Exception:
                disabled = False
            if disabled:
                break

            try:
                driver.execute_script("arguments[0].click();", next_btn)
            except Exception:
                try:
                    next_btn.click()
                except Exception:
                    break
            time.sleep(2.5)

        items = _sort_pcns(list(collected.values()))
        print(f"[PCN][part] '{query}' 검색 결과 {len(items)}건")
        return items

    except Exception as exc:
        _save_debug_state(driver, "pcn_part_search_error")
        print(f"[PCN][part] 파트 검색 실패: {exc}")
        return []
    finally:
        driver.quit()


def find_matching_customers_for_part(
    customer_parts: list[dict],
    part_query: str,
    pcns: list[dict] | None = None,
) -> list[dict]:
    query = str(part_query or "").strip().upper()
    if not query:
        return []

    base_query = get_base_key(query)
    filtered_customers: list[dict] = []
    seen_rows: set[tuple[str, str, str]] = set()
    for cp in customer_parts:
        part_number = str(cp.get("part_number") or "").strip().upper()
        if not part_number:
            continue
        if not (_text_has_part_token(part_number, query) or (base_query and get_base_key(part_number) == base_query)):
            continue
        key = (str(cp.get("company") or ""), str(cp.get("email") or ""), str(cp.get("part_number") or ""))
        if key in seen_rows:
            continue
        seen_rows.add(key)
        filtered_customers.append({
            "company": cp.get("company", ""),
            "email": cp.get("email", ""),
            "part_number": cp.get("part_number", ""),
        })

    if not pcns:
        return filtered_customers

    if not filtered_customers:
        return []

    query_augmented_pcns: list[dict] = []
    for item in pcns:
        clone = dict(item)
        affected_parts = [str(x).upper() for x in clone.get("affected_parts") or [] if str(x).strip()]
        if query not in affected_parts:
            affected_parts.append(query)
        clone["affected_parts"] = affected_parts
        query_augmented_pcns.append(clone)

    return match_parts_to_pcns(filtered_customers, query_augmented_pcns)


# ──────────────────────────────────────────────────────────────────────────────
# 매칭 로직
# ──────────────────────────────────────────────────────────────────────────────

def extract_base_parts_from_pcn(pcn: dict) -> list[str]:
    text = pcn.get("description", "")
    found = PART_PATTERN.findall(text)

    affected_parts = pcn.get("affected_parts", [])
    if isinstance(affected_parts, str):
        affected_parts = [affected_parts]
    elif not isinstance(affected_parts, list):
        affected_parts = []

    merged = []
    seen = set()

    for item in list(found) + list(affected_parts):
        part = str(item).strip().upper()
        if part and part not in seen:
            seen.add(part)
            merged.append(part)

    return merged



def get_base_key(part_number: str) -> str:
    """
    예:
    - ATMEGA328PB-AU -> ATMEGA328PB
    - MIC5205-5.0YM5-TR -> MIC5205
    - MCP1700T-3302E/TT -> MCP1700T
    """
    part = str(part_number or "").upper().strip()
    if not part:
        return ""

    part = part.split("/")[0].strip()
    part = part.split(" ")[0].strip()
    part = part.split("-")[0].strip()
    return part



def load_customer_parts(excel_path: str) -> list[dict]:
    """
    엑셀에서 고객사 파트번호 목록을 로드합니다.
    반환: [{"company": ..., "part_number": ..., "email": ...}, ...]
    """
    wb = load_workbook(excel_path, data_only=True)

    if "Extracted" in wb.sheetnames:
        ws = wb["Extracted"]
    elif "Unique" in wb.sheetnames:
        ws = wb["Unique"]
    else:
        ws = wb.active

    rows = list(ws.iter_rows(values_only=True))
    if not rows:
        return []

    header = [str(c).strip() if c else "" for c in rows[0]]
    col_map = {}

    for i, h in enumerate(header):
        h_lower = h.lower()
        if "customer" in h_lower or "end" in h_lower or "company" in h_lower:
            col_map["company"] = i
        elif "part" in h_lower:
            col_map["part"] = i
        elif "email" in h_lower or "mail" in h_lower:
            col_map["email"] = i

    if not col_map:
        col_map = {"company": 0, "part": 1, "email": 2}

    records = []
    seen = set()

    for row in rows[1:]:
        try:
            company = str(row[col_map["company"]] or "").strip()
            part = str(row[col_map["part"]] or "").strip()
            email = str(row[col_map["email"]] or "").strip()

            if not (company and part and email and "@" in email):
                continue

            if email.lower().endswith("@example.com"):
                continue

            dedupe_key = (company.lower(), part.upper(), email.lower())
            if dedupe_key in seen:
                continue

            seen.add(dedupe_key)
            records.append({
                "company": company,
                "part_number": part,
                "email": email,
            })
        except (IndexError, TypeError, KeyError):
            continue

    print(f"[Excel] {len(records)}개 고객 파트 항목 로드 완료 / sheet={ws.title}")
    return records



def match_parts_to_pcns(customer_parts: list[dict], pcns: list[dict]) -> list[dict]:
    """
    고객 파트번호 목록과 PCN 영향 파트를 매칭합니다.
    반환: [{"company", "email", "pcns":[...]}]
    """
    results = []

    for pcn in pcns:
        base_parts_in_pcn = extract_base_parts_from_pcn(pcn)
        pcn_base_keys = {get_base_key(p) for p in base_parts_in_pcn if get_base_key(p)}
        pcn_desc_upper = str(pcn.get("description", "")).upper()

        for cp in customer_parts:
            customer_part = str(cp["part_number"]).upper().strip()
            cust_base = get_base_key(customer_part)

            if not cust_base:
                continue

            matched = (
                cust_base in pcn_base_keys
                or cust_base in pcn_desc_upper
                or customer_part in pcn_desc_upper
            )

            if matched:
                results.append({
                    "company": cp["company"],
                    "email": cp["email"],
                    "part_number": cp["part_number"],
                    "pcn_number": pcn["pcn_number"],
                    "date": pcn["date"],
                    "description": pcn["description"],
                    "pcn_type": pcn["pcn_type"],
                    "pcn_url": pcn.get("pcn_url", ""),
                })

    seen = set()
    unique = []

    for r in results:
        key = (r["company"], r["email"], r["pcn_number"], r["part_number"])
        if key not in seen:
            seen.add(key)
            unique.append(r)

    company_map: dict[tuple[str, str], dict] = {}
    for r in unique:
        key = (r["company"], r["email"])
        if key not in company_map:
            company_map[key] = {
                "company": r["company"],
                "email": r["email"],
                "pcns": [],
            }

        company_map[key]["pcns"].append({
            "pcn_number": r["pcn_number"],
            "date": r["date"],
            "description": r["description"],
            "pcn_type": r["pcn_type"],
            "part_number": r["part_number"],
            "pcn_url": r.get("pcn_url", ""),
        })

    return list(company_map.values())


# ──────────────────────────────────────────────────────────────────────────────
# CLI
# ──────────────────────────────────────────────────────────────────────────────

def main():
    parser = argparse.ArgumentParser(description="Microchip PCN 검색 및 고객 매칭")
    parser.add_argument(
        "--excel",
        default="data/Report_260220_EndCustomer_PartNumber_with_Emails.xlsx",
    )
    parser.add_argument("--days", type=int, default=7, help="최근 N일 PCN 검색 (호환용)")
    parser.add_argument("--start-date", default=None, help="검색 시작일 (YYYY-MM-DD)")
    parser.add_argument("--end-date", default=None, help="검색 종료일 (YYYY-MM-DD)")
    parser.add_argument("--output", default="matched_results.json")
    parser.add_argument("--headless", action="store_true")
    args = parser.parse_args()

    start_dt, end_dt = resolve_date_range(
        start_date=args.start_date,
        end_date=args.end_date,
        days_back=args.days,
    )

    pcns = fetch_recent_pcns(
        days_back=args.days,
        headless=args.headless,
        start_date=start_dt,
        end_date=end_dt,
    )
    if not pcns:
        print("[완료] 해당 기간에 발행된 PCN이 없거나 수집 실패.")
        return

    print(f"\n[PCN] 수집된 PCN {len(pcns)}건:")
    for p in pcns:
        print(f"  {p['date']:12s}  {p['pcn_number']:25s}  {p['description'][:60]}...")

    customer_parts = load_customer_parts(args.excel)
    matched = match_parts_to_pcns(customer_parts, pcns)

    if not matched:
        print("\n[결과] 해당 기간 PCN과 매칭되는 고객이 없습니다.")
        return

    print(f"\n{'=' * 65}")
    print(f"  📋 PCN 영향 고객 목록 ({len(matched)}개 업체)")
    print(f"{'=' * 65}")

    for i, m in enumerate(matched, 1):
        pcn_nums = ", ".join(p["pcn_number"] for p in m["pcns"])
        parts = ", ".join(p["part_number"] for p in m["pcns"])

        print(f"  {i:2d}. {m['company']:<40s}")
        print(f"      Email: {m['email']}")
        print(f"      PCN  : {pcn_nums}")
        print(f"      Part : {parts}")
        print()

    output_path = Path(args.output)
    output_path.write_text(
        json.dumps(matched, ensure_ascii=False, indent=2),
        encoding="utf-8",
    )
    print(f"[저장] 결과 저장 완료: {output_path}")


if __name__ == "__main__":
    main()
